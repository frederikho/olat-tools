"""Participant list ("Teilnehmerliste") of a course, written straight to private_downloads/ - never printed.

The REST API serves member lists only to owners of the course (or administrators / learn resource managers):
RepositoryEntryWebService.getParticipants checks isAuthorEditor, CourseWebService.getParticipants checks isManager - both = owner role
on the entry. As a mere participant or coach of a course every call returns 403 (seen 2026-12-06 on Academic Writing WS25/26).

The Homepage column is https://olat.vcrp.de/url/Identity/<user key> - the same link the results Excel and the grading workbook carry,
so the instructor can match names to grades. Only counts, status codes and column NAMES are printed.
"""
import datetime
import re

import openpyxl
from openpyxl.styles import Font

from . import client

HOMEPAGE = "https://olat.vcrp.de/url/Identity/{key}"
BASE_COLUMNS = ["Nachname", "Vorname", "Anmeldename", "E-Mail", "Homepage", "Quelle"]


def _sources(entry_key, course_id):
    return [("Kurs", f"/repo/courses/{course_id}/participants"),
            ("Gruppen", f"/repo/courses/{course_id}/participants/groups"),
            ("Eintrag", f"/repo/entries/{entry_key}/participants")]


def fetch_participants(entry_key, timeout=30):
    """Returns (course title, {user key: UserVO + sources}, [(source, status, count)]). Nothing is printed here."""
    status, entry = client.get_json(f"/repo/entries/{entry_key}", timeout=timeout)
    if status != 200:
        raise RuntimeError(f"GET /repo/entries/{entry_key} -> {status}")
    course_id = entry["olatResourceId"]
    users, report = {}, []
    for name, path in _sources(entry_key, course_id):
        st, data = client.get_json(path, timeout=timeout)
        report.append((name, st, len(data) if st == 200 and isinstance(data, list) else None))
        if st != 200 or not isinstance(data, list):
            continue
        for u in data:
            rec = users.setdefault(u["key"], dict(u, _sources=[]))
            rec["_sources"].append(name)
    return entry.get("displayname", str(entry_key)), users, report


def write_xlsx(title, users, out_dir=None, now=None):
    """Writes the list; returns (path, column names). Columns: base columns + every user property the server sent."""
    now = now or datetime.datetime.now()
    prop_names = []
    for u in users.values():
        for p in u.get("properties") or []:
            if p.get("name") and p["name"] not in prop_names:
                prop_names.append(p["name"])
    header = BASE_COLUMNS + prop_names
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Teilnehmer"
    ws.append(header)
    for cell in ws[1]:
        cell.font = Font(bold=True)
    for u in sorted(users.values(), key=lambda u: ((u.get("lastName") or "").lower(), (u.get("firstName") or "").lower())):
        props = {p.get("name"): p.get("value") for p in u.get("properties") or []}
        link = HOMEPAGE.format(key=u["key"])
        ws.append([u.get("lastName"), u.get("firstName"), u.get("login"), u.get("email"), link, ", ".join(u["_sources"])]
                  + [props.get(n) for n in prop_names])
        ws.cell(ws.max_row, 5).hyperlink = link
    for col, width in zip("ABCDEF", (22, 18, 16, 32, 44, 18)):
        ws.column_dimensions[col].width = width
    ws.freeze_panes = "A2"
    wb.properties.creator = ""
    out_dir = out_dir or client.PRIVATE_DIR
    out_dir.mkdir(parents=True, exist_ok=True)
    safe = re.sub(r"[^\w.-]+", "_", title).strip("_")
    path = out_dir / f"Teilnehmerliste_{safe}_{now:%Y-%m-%d}.xlsx"
    wb.save(path)
    return path, header
