"""Test results with answer texts: course archive via REST, then an anonymised copy of each results Excel.

PRIVACY (the rules of the course-folder CLAUDE.md): student data goes from OLAT straight to disk and never through the chat.
 - The archive zip is processed in memory and never written to disk.
 - Only the per-test results Excel (<node>/Resultate/<test>.xlsx) is kept, in PRIVATE_DIR (mode 600). The agent must never read it.
 - The anonymised copies in ANON_DIR may be read by the agent. Everything here prints only status, counts and header names.

The archive covers EVERY test node of the course (no per-node choice) and is built asynchronously on the server (~1 min for EnvCBA).
The archive entry stays on the OLAT server afterwards (no delete endpoint) - the user removes it in the course.
"""
import io
import json
import os
import re
import time
import warnings
import zipfile
from pathlib import Path

from . import client

# Columns removed from the anonymised copy, matched by header text (not by position).
# IDENTIFIER_HEADERS are dropped in EVERY sheet ('Abdeckung Resultate' repeats them). Anmeldename, Vorname, Nachname were named by the user;
# Matrikelnummer and E-Mail were added as further direct identifiers. 'Homepage' (link to the OLAT profile) is deliberately KEPT: the user
# needs it as the identifier, so the copies are pseudonymised, not fully anonymous. 'Laufnummer' (column A) is kept as well.
IDENTIFIER_HEADERS = {"anmeldename", "vorname", "nachname", "matrikelnummer", "e-mail", "email"}
# Columns the user does not need for grading by hand (OLAT's own scoring of essays, timing, accommodation data); only on 'Resultate'.
# 'Zusatz Zeit' / 'Nachteilsausgleich' are also sensitive. Not dropped: Datum, Gesamtdauer (s), the per-question Kommentar / Dauer (s).
RESULT_SHEET = "Resultate"
RESULT_DROP_HEADERS = {"status", "kursbaustein punkte", "kursbaustein bestanden", "punkte", "manuelle punkte", "endgültige punkte",
                       "bestanden", "zusatz zeit (min.)", "nachteilsausgleich (min.)", "pkt", "start"}
ANSWER_HEADER = re.compile(r"^\d+_\w+$")      # answer columns: 1_U1, 2_U1, ...
ANSWER_WIDTH = 90                              # characters: wide enough to read an essay answer
# fixed widths (characters) for other columns of the results sheet, by header text; all remaining columns are sized by their content (10-40)
COLUMN_WIDTHS = {"kommentar": 25, "dauer (s)": 9, "datum": 15}   # Datum is a datetime shown as 'm/d/yy h:mm' (~14 characters)
HEADER_SEARCH_ROWS = 6        # the header row is row 2 on 'Resultate'; other sheets are searched in the first rows
FINISHED_STATES = (None,)     # taskStatus is null once the finished task has left the task table (seen: newTask -> inWork -> null)
FAILED_STATES = ("failed", "cancelled")


# --- course archive --------------------------------------------------------------------------------------------------------------
def _archives(course_id):
    status, body = client.request("GET", f"/repo/courses/{course_id}/archives")
    if status != 200:
        raise RuntimeError(f"archives -> HTTP {status}")
    return json.loads(body).get("exportMetadata") or []


def archive_list(course_id):
    """[{key, title, filename, taskStatus}] of the course archives on the server."""
    return [{k: a.get(k) for k in ("key", "title", "filename", "taskStatus")} for a in _archives(course_id)]


def archive_start(course_id, title="Test results archive"):
    """Starts an archive of the course: no logs, chat, course results or PDFs (they are not needed). Returns its key."""
    options = {"title": title, "resultsWithPDFs": False, "logFiles": False, "courseResults": False, "courseChat": False}
    status, body = client.request("POST", f"/repo/courses/{course_id}/archives", data=json.dumps(options).encode(),
                                  content_type="application/json")
    if status != 200:
        raise RuntimeError(f"start archive -> HTTP {status}")
    return json.loads(body)["key"]


def archive_wait(course_id, key, timeout=300, interval=10, log=lambda msg: None):
    """Polls until the archive task has finished. Raises on failure or timeout."""
    started, seen_active = time.time(), False
    while time.time() - started < timeout:
        entry = next((a for a in _archives(course_id) if a.get("key") == key), None)
        if entry is None:
            raise RuntimeError(f"archive {key} not in the list")
        state = entry.get("taskStatus")
        log(f"[{time.time() - started:3.0f}s] archive {key}: {state}")
        if state in FAILED_STATES:
            raise RuntimeError(f"archive {key} {state}")
        seen_active = seen_active or state is not None
        if state in FINISHED_STATES and seen_active:
            return
        time.sleep(interval)
    raise TimeoutError(f"archive {key} not finished after {timeout}s")


def archive_fetch(course_id, key):
    """Downloads the archive in memory, keeps only the results Excel files, writes the anonymised copies.

    Returns [(kept file name, anonymised file name, dropped columns, leak-check hits)].
    """
    status, body = client.request("GET", f"/repo/courses/{course_id}/archives/{key}/file", accept="application/zip")
    if status != 200 or not body:
        raise RuntimeError(f"archive file -> HTTP {status} (204 = not ready yet)")
    archive = zipfile.ZipFile(io.BytesIO(body))
    client.PRIVATE_DIR.mkdir(exist_ok=True)
    results = []
    for name in archive.namelist():
        parts = name.split("/")
        if len(parts) == 3 and parts[1] == "Resultate" and parts[2].lower().endswith(".xlsx"):
            target = client.PRIVATE_DIR / parts[2]
            target.write_bytes(archive.read(name))
            os.chmod(target, 0o600)
            anon, dropped, hits = anonymize(target)
            results.append((target.name, anon.name, dropped, hits))
    return results


def archive_run(course_id, title="Test results archive", log=print):
    """Start, wait, download, anonymise. Returns the archive key and the results of archive_fetch."""
    key = archive_start(course_id, title)
    log(f"archive started, key {key}")
    archive_wait(course_id, key, log=log)
    return key, archive_fetch(course_id, key)


# --- anonymisation ---------------------------------------------------------------------------------------------------------------
def _header(ws):
    """(header row, identifier columns) of a sheet; (None, []) if it has none. The header row is searched in the first rows."""
    for row in range(1, HEADER_SEARCH_ROWS + 1):
        cols = [c for c in range(1, ws.max_column + 1) if str(ws.cell(row, c).value or "").strip().lower() in IDENTIFIER_HEADERS]
        if cols:
            return row, cols
    return None, []


def _identifiers(ws, header_row, cols):
    """Strings from the identifier columns (logins, matriculation numbers, name parts) - memory only, for the leak check."""
    found = set()
    for c in cols:
        for r in range(header_row + 1, ws.max_row + 1):
            v = ws.cell(r, c).value
            s = str(v).strip().lower() if v is not None else ""
            if not s:
                continue
            if s.isdigit() or "@" in s or "/" in s or (len(s) >= 4 and " " not in s):
                found.add(s)
            found.update(tok for tok in re.split(r"[\s\-,.]+", s) if len(tok) >= 4)
    return found


def _format(ws, header_row):
    """Readable widths after the columns were deleted (openpyxl does not shift column widths): wide, wrapped answer columns."""
    from openpyxl.styles import Alignment
    from openpyxl.utils import get_column_letter
    for c in range(1, ws.max_column + 1):
        head = str(ws.cell(header_row, c).value or "")
        letter = get_column_letter(c)
        if ws.title == RESULT_SHEET and ANSWER_HEADER.match(head):
            ws.column_dimensions[letter].width = ANSWER_WIDTH
            for r in range(header_row + 1, ws.max_row + 1):
                ws.cell(r, c).alignment = Alignment(wrap_text=True, vertical="top")
        elif head.strip().lower() in COLUMN_WIDTHS and ws.title == RESULT_SHEET:
            ws.column_dimensions[letter].width = COLUMN_WIDTHS[head.strip().lower()]
        else:
            longest = max((len(str(ws.cell(r, c).value)) for r in range(1, min(ws.max_row, header_row + 3) + 1)
                           if ws.cell(r, c).value is not None), default=0)
            ws.column_dimensions[letter].width = min(max(longest + 2, 10), 40)
    if ws.title == RESULT_SHEET:
        ws.freeze_panes = ws.cell(header_row + 1, 3)       # keep Laufnummer + Homepage and the header visible while scrolling


def anonymize(src, outdir=None):
    """Writes <outdir>/<name>_anonymized.xlsx without the identifier and the unneeded result columns, with empty author properties.

    Leak check: none of the dropped identifier values may appear in any cell of the saved file. Returns (path, dropped columns, hit coordinates).
    Needs openpyxl (system python lacks it: run through ~/.venvs/olat/bin/python).
    """
    try:
        import openpyxl
    except ImportError:
        raise SystemExit("openpyxl missing - run with ~/.venvs/olat/bin/python")
    warnings.filterwarnings("ignore", message="Unknown extension")
    outdir = outdir or client.ANON_DIR
    os.makedirs(outdir, exist_ok=True)
    wb = openpyxl.load_workbook(src)
    plan, header_rows, ids, dropped = {}, {}, set(), []
    for ws in wb.worksheets:                      # pass 1: find the columns and collect identifier values before anything is deleted
        header_row, id_cols = _header(ws)
        if not id_cols:
            continue
        extra = [c for c in range(1, ws.max_column + 1)
                 if ws.title == RESULT_SHEET and str(ws.cell(header_row, c).value or "").strip().lower() in RESULT_DROP_HEADERS]
        plan[ws.title], header_rows[ws.title] = sorted(set(id_cols + extra)), header_row
        dropped += [f"{ws.title}:{ws.cell(header_row, c).value}" for c in plan[ws.title]]
        ids |= _identifiers(ws, header_row, id_cols)
    for ws in wb.worksheets:                      # pass 2: delete right to left, then make the sheet readable
        for c in sorted(plan.get(ws.title, []), reverse=True):
            ws.delete_cols(c)
        if ws.title in header_rows:
            _format(ws, header_rows[ws.title])
    wb.properties.creator = ""
    wb.properties.lastModifiedBy = ""
    out = os.path.join(outdir, os.path.splitext(os.path.basename(src))[0] + "_anonymized.xlsx")
    wb.save(out)

    pattern = re.compile("|".join(r"(?<!\w)" + re.escape(i) + r"(?!\w)" for i in ids)) if ids else None
    hits = []
    for sheet in openpyxl.load_workbook(out).worksheets:
        for row in sheet.iter_rows():
            for cell in row:
                if pattern and isinstance(cell.value, (str, int, float)) and pattern.search(str(cell.value).lower()):
                    hits.append(f"{sheet.title}!{cell.coordinate}")
        hits += [f"{sheet.title}!hyperlink:{h.ref}" for h in getattr(sheet, "_hyperlinks", [])]
    return Path(out), dropped, hits
