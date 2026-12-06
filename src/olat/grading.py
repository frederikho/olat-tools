"""Grading workbook: Claude's assessment next to the instructor's own points, rebuilt without ever overwriting the instructor's columns.

Inputs
  - the anonymised results Excel (`anonymized/*_anonymized.xlsx`): attempts, question titles, answers
  - an assessment JSON written by the agent:
        {"test": "...", "assessed_on": "2026-12-06", "instructions": "<path of the grading instructions>",
         "attempts": {"<Homepage link>": {"<question title>": {"points": 1.5, "comment": "..."}, ...}, ...}}
Output
  - the grading workbook (sheets Overview, Grading, Info). In sheet Grading the columns "Your points" and "Your comment" belong to the
    instructor: on every rebuild they are read back from the existing file and written again unchanged (key = Homepage link + question title).
    "Final points" = your points if filled, else Claude's. The previous file is copied to `backups/` first; an open file (LibreOffice lock) is refused.
The workbook identifies students only by the OLAT profile link (Homepage). The agent never resolves these links.
"""
import datetime
import json
import re
import shutil
from pathlib import Path

import openpyxl
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.worksheet.datavalidation import DataValidation

GRADING = "Grading"
OVERVIEW = "Overview"
ORPHANS = "Orphaned edits"
TOTAL = "Total"
HEADER = ["Nr", "Student (OLAT profile)", "Question", "Max", "Student answer", "Claude points", "Claude comment",
          "Your points", "Your comment", "Final points"]
COL = {name: i + 1 for i, name in enumerate(HEADER)}
YOURS = ("Your points", "Your comment")

GREY = PatternFill("solid", fgColor="EDEDED")
YELLOW = PatternFill("solid", fgColor="FFF2CC")
GREEN = PatternFill("solid", fgColor="E2EFDA")
HEAD = PatternFill("solid", fgColor="D9E1F2")
TOP = Border(top=Side(style="medium"))
PARTIAL = PatternFill("solid", fgColor="F4B183", bgColor="F4B183")   # orange: less than full points
ZERO = PatternFill("solid", fgColor="E06666", bgColor="E06666")      # red: 0 points
WRAP = Alignment(wrap_text=True, vertical="top")


class GradingError(RuntimeError):
    pass


# --- reading the anonymised results ----------------------------------------------------------------------------------------------
def max_points(title):
    m = re.search(r"\((\d+(?:[.,]\d+)?)\s*Points?\)", title or "", re.I)
    return float(m.group(1).replace(",", ".")) if m else 0.0


def short_title(title):
    return re.sub(r"\s*\(.*?\)\s*$", "", title or "").replace("Question ", "Q")


def read_attempts(anon_xlsx):
    """(questions, attempts): questions = [(title, max)] with max > 0; attempts = [{nr, homepage, answers: {title: text}}]."""
    ws = openpyxl.load_workbook(anon_xlsx, read_only=True)["Resultate"]
    rows = [list(r) for r in ws.iter_rows(values_only=True)]
    titles, header = rows[0], rows[1]
    blocks = []                                    # (title, [answer column indices])
    for i, h in enumerate(header):
        if i < len(titles) and titles[i]:
            blocks.append((str(titles[i]).strip(), []))
        if blocks and h and re.fullmatch(r"\d+_(U\d+|C\d+)", str(h)):
            blocks[-1][1].append(i)
    questions = [(t, max_points(t)) for t, _ in blocks if max_points(t) > 0]
    col = {h: i for i, h in enumerate(header) if h in ("Laufnummer", "Homepage")}
    attempts = []
    for r in rows[2:]:
        if not any(v not in (None, "") for v in r):
            continue
        answers = {}
        for title, cols in blocks:
            if max_points(title) <= 0:
                continue
            texts = [str(r[i]).strip() for i in cols if str(header[i]).split("_")[1].startswith("U") and r[i] not in (None, "")]
            chosen = [chr(ord("A") + int(str(header[i]).split("_C")[1])) for i in cols if "_C" in str(header[i]) and r[i] not in (None, "")]
            answers[title] = "\n".join(texts) if texts else (f"Option {', '.join(chosen)}" if chosen else "(no answer)")
        attempts.append({"nr": r[col["Laufnummer"]], "homepage": r[col["Homepage"]] or f"attempt {r[col['Laufnummer']]}",
                         "answers": answers})
    return questions, attempts


# --- the instructor's columns of an existing workbook ----------------------------------------------------------------------------
def read_instructor_edits(path):
    """{(homepage, question): (your points, your comment)} for every row where the instructor filled something in, plus the Claude points then."""
    edits = {}
    if not Path(path).exists():
        return edits
    wb = openpyxl.load_workbook(path)
    for name in (GRADING, ORPHANS):
        if name not in wb.sheetnames:
            continue
        ws = wb[name]
        head = [c.value for c in ws[1]]
        idx = {h: i for i, h in enumerate(head) if h}
        for row in ws.iter_rows(min_row=2, values_only=True):
            pts, com = row[idx["Your points"]], row[idx["Your comment"]]
            if pts in (None, "") and com in (None, ""):
                continue
            key = (row[idx["Student (OLAT profile)"]], row[idx["Question"]])
            edits[key] = (pts, com, row[idx["Claude points"]] if "Claude points" in idx else None)
    return edits


def _lock_file(path):
    path = Path(path)
    return path.with_name(f".~lock.{path.name}#")


# --- building --------------------------------------------------------------------------------------------------------------------
def build(anon_xlsx, assessment_json, out_xlsx, now=None):
    """Writes the grading workbook. Returns a dict with counts and warnings (no student data)."""
    out = Path(out_xlsx)
    if _lock_file(out).exists():
        raise GradingError(f"{out.name} is open (LibreOffice lock file) - close it first; nothing was written")
    assessment = json.loads(Path(assessment_json).read_text(encoding="utf-8"))
    questions, attempts = read_attempts(anon_xlsx)
    edits = read_instructor_edits(out)
    now = now or datetime.datetime.now()
    backup = None
    if out.exists():
        bdir = out.parent / "backups"
        bdir.mkdir(exist_ok=True)
        backup = bdir / f"{out.stem} {now:%Y-%m-%d %H-%M-%S}{out.suffix}"
        shutil.copy2(out, backup)

    wb = openpyxl.Workbook()
    ov = wb.active
    ov.title = OVERVIEW
    gr = wb.create_sheet(GRADING)
    gr.append(HEADER)
    for cell in gr[1]:
        cell.font = Font(bold=True)
        cell.fill = HEAD
        cell.alignment = WRAP
    used, changed_claude, missing = set(), [], 0
    first_rows = {}                                # nr -> (first, last) question rows in Grading
    total_rows = []
    for att in attempts:
        mine = assessment.get("attempts", {}).get(att["homepage"], {})
        first = gr.max_row + 1
        for title, mx in questions:
            a = mine.get(title, {})
            cp, cc = a.get("points"), a.get("comment", "")
            if cp is None:
                missing += 1
                cc = cc or "not yet assessed"
            key = (att["homepage"], title)
            yp, yc, old_cp = edits.get(key, (None, None, None))
            if key in edits:
                used.add(key)
                if old_cp is not None and cp is not None and float(old_cp) != float(cp):
                    changed_claude.append(f"Nr {att['nr']} {short_title(title)}: Claude {old_cp} -> {cp}, your points kept")
            r = gr.max_row + 1
            gr.append([att["nr"], att["homepage"], title, mx, att["answers"].get(title, ""), cp, cc, yp, yc,
                       f'=IF(H{r}="",F{r},H{r})'])
        last = gr.max_row
        first_rows[att["nr"]] = (first, last)
        link = gr.cell(first, COL["Student (OLAT profile)"])
        if str(att["homepage"]).startswith("http"):
            link.hyperlink = att["homepage"]
            link.font = Font(color="0563C1", underline="single")
        for c in range(1, len(HEADER) + 1):
            gr.cell(first, c).border = TOP
        t = last + 1                               # total row of this student (formulas; never read back as an edit)
        gr.append([att["nr"], att["homepage"], TOTAL, f"=SUM(D{first}:D{last})", None, f"=SUM(F{first}:F{last})", None, None, None,
                   f"=SUM(J{first}:J{last})"])
        total_rows.append(t)
    _style_grading(gr)
    for t in total_rows:
        for c in range(1, len(HEADER) + 1):
            cell = gr.cell(t, c)
            cell.fill = HEAD
            cell.font = Font(bold=True)

    # orphaned instructor edits (attempt or question no longer in the results): kept, never dropped
    orphans = [k for k in edits if k not in used]
    if orphans:
        os_ = wb.create_sheet(ORPHANS)
        os_.append(HEADER)
        for hp, q in orphans:
            yp, yc, cp = edits[(hp, q)]
            os_.append([None, hp, q, None, None, cp, None, yp, yc, None])

    _write_overview(ov, assessment, questions, attempts, first_rows)
    info = wb.create_sheet("Info")
    for line in [
        ("Test", assessment.get("test", "")),
        ("Results file (anonymised)", Path(anon_xlsx).name),
        ("Claude's assessment", f"{Path(assessment_json).name}, assessed {assessment.get('assessed_on', '')}"),
        ("Grading instructions", assessment.get("instructions", "")),
        ("Built", f"{now:%Y-%m-%d %H:%M}"),
        ("How to change a grade", "Sheet Grading: type your points / comment into the yellow columns. Final points = yours if filled, else "
                                  "Claude's. Leave the grey columns alone - they are rewritten on every rebuild; yellow columns are kept."),
        ("Privacy", "Students appear only as OLAT profile links. Claude does not open them."),
    ]:
        info.append(line)
    info.column_dimensions["A"].width = 26
    info.column_dimensions["B"].width = 110
    for row in info.iter_rows():
        row[0].font = Font(bold=True)
        row[1].alignment = WRAP
    for ws in (ov, gr):                            # printing: landscape, all columns on one page width
        ws.page_setup.orientation = "landscape"
        ws.page_setup.paperSize = ws.PAPERSIZE_A4
        ws.sheet_properties.pageSetUpPr.fitToPage = True
        ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 0
    gr.print_title_rows = "1:1"
    out.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out)
    return {"attempts": len(attempts), "questions": len(questions), "kept_edits": len(used), "orphaned_edits": len(orphans),
            "not_assessed": missing, "claude_changed_under_your_points": changed_claude, "backup": backup.name if backup else None}


def _style_grading(gr):
    widths = {"Nr": 5, "Student (OLAT profile)": 44, "Question": 20, "Max": 6, "Student answer": 62, "Claude points": 9,
              "Claude comment": 52, "Your points": 9, "Your comment": 36, "Final points": 9}
    for name, w in widths.items():
        gr.column_dimensions[openpyxl.utils.get_column_letter(COL[name])].width = w
    fills = {"Claude points": GREY, "Claude comment": GREY, "Your points": YELLOW, "Your comment": YELLOW, "Final points": GREEN}
    for row in gr.iter_rows(min_row=2):
        for cell in row:
            cell.alignment = WRAP
            name = HEADER[cell.column - 1]
            if name in fills:
                cell.fill = fills[name]
            if name == "Final points":
                cell.font = Font(bold=True)
    for name in ("Your points", "Your comment"):
        gr.cell(1, COL[name]).fill = YELLOW
    gr.freeze_panes = "C2"
    gr.auto_filter.ref = f"A1:{openpyxl.utils.get_column_letter(len(HEADER))}{gr.max_row}"
    if gr.max_row >= 2:
        dv = DataValidation(type="decimal", operator="between", formula1="0", formula2="100", allow_blank=True,
                            error="Points must be a number (half points: 0.5)", errorTitle="Your points")
        gr.add_data_validation(dv)
        dv.add(f"H2:H{gr.max_row}")
        for name in ("Claude points", "Final points"):
            c = openpyxl.utils.get_column_letter(COL[name])
            _flag_points(gr, f"{c}2:{c}{gr.max_row}", f"{c}2", "$D2", extra=f'$C2<>"{TOTAL}"')


def _flag_points(ws, cell_range, top_left, max_ref, extra=None):
    """Conditional colours (live, also for the instructor's own points): red = 0 of a positive max, orange = less than the max."""
    more = f",{extra}" if extra else ""
    ws.conditional_formatting.add(cell_range, FormulaRule(
        formula=[f"AND(ISNUMBER({top_left}),{top_left}=0,{max_ref}>0{more})"], fill=ZERO, stopIfTrue=True))
    ws.conditional_formatting.add(cell_range, FormulaRule(
        formula=[f"AND(ISNUMBER({top_left}),{top_left}<{max_ref}{more})"], fill=PARTIAL, stopIfTrue=True))


def _write_overview(ov, assessment, questions, attempts, first_rows):
    ov["A1"] = assessment.get("test", "Grading")
    ov["A1"].font = Font(bold=True, size=14)
    ov["A2"] = "Points = final points: yours where you entered some, else Claude's."
    ov["A3"] = "To change a grade: sheet 'Grading', yellow columns only. 'Your changes' = questions where you entered something."
    ov["A4"] = "Colours: orange = less than full points, red = 0 points (in both sheets; they follow your changes)."
    head = ["Nr", "Student (OLAT profile)"] + [short_title(t) for t, _ in questions] + ["Total", "Max", "Your changes"]
    ov.append([])
    ov.append(head)
    hrow = ov.max_row
    for cell in ov[hrow]:
        cell.font = Font(bold=True)
        cell.fill = HEAD
    total_max = sum(mx for _, mx in questions)
    max_row = ov.max_row + 1
    ov.append([None, "Max points"] + [mx for _, mx in questions] + [total_max, None, None])
    for cell in ov[ov.max_row]:
        cell.font = Font(italic=True, color="666666")
    for att in attempts:
        first, last = first_rows[att["nr"]]
        r = ov.max_row + 1
        q_cells = [f"=Grading!J{first + k}" for k in range(len(questions))]
        lastq = openpyxl.utils.get_column_letter(2 + len(questions))
        ov.append([att["nr"], att["homepage"]] + q_cells +
                  [f"=SUM(C{r}:{lastq}{r})", total_max, f"=SUMPRODUCT((Grading!H{first}:H{last}<>\"\")+(Grading!I{first}:I{last}<>\"\")>0)"])
        if str(att["homepage"]).startswith("http"):
            ov.cell(r, 2).hyperlink = att["homepage"]
            ov.cell(r, 2).font = Font(color="0563C1", underline="single")
        ov.cell(r, 3 + len(questions)).font = Font(bold=True)
    if attempts:
        lastq = openpyxl.utils.get_column_letter(2 + len(questions))
        _flag_points(ov, f"C{max_row + 1}:{lastq}{ov.max_row}", f"C{max_row + 1}", f"C${max_row}")
    ov.column_dimensions["A"].width = 5
    ov.column_dimensions["B"].width = 44
    for k in range(len(questions) + 3):
        ov.column_dimensions[openpyxl.utils.get_column_letter(3 + k)].width = 8
    ov.column_dimensions[openpyxl.utils.get_column_letter(5 + len(questions))].width = 13
    ov.freeze_panes = ov.cell(hrow + 1, 3)
