from openpyxl.styles import Font, PatternFill, Alignment
from collections import OrderedDict

from src.config import SPRINTS, FEATURES, TEAM_NAME, PROJECT_NAME, SPRINT_CAPACITY, PROJECT_START_SPRINT
from src.utils import (
    style_header, style_subheader, style_cell, style_gantt_block,
    set_col_width, set_row_height, COLOURS
)
from src.dashboard import compute_schedule


def build_project_plan(wb):
    ws = wb.create_sheet("Project Plan")
    ws.sheet_view.showGridLines = False

    schedule = compute_schedule(FEATURES, SPRINTS, SPRINT_CAPACITY, PROJECT_START_SPRINT)

    FIXED_COLS = 5
    SPRINT_START_COL = FIXED_COLS + 1
    total_cols = FIXED_COLS + len(SPRINTS)

    # ── Title ─────────────────────────────────────────────────
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=total_cols)
    title = ws.cell(row=1, column=1, value=f"{PROJECT_NAME} — {TEAM_NAME}")
    title.font = Font(name="Arial", bold=True, size=16, color=COLOURS["header_fg"])
    title.fill = PatternFill("solid", start_color=COLOURS["header_bg"])
    title.alignment = Alignment(horizontal="center", vertical="center")
    set_row_height(ws, 1, 40)

    # ── Month header row ──────────────────────────────────────
    row = 2
    month_spans = OrderedDict()
    for i, sprint in enumerate(SPRINTS):
        month = sprint["start"].strftime("%b %Y")
        if month not in month_spans:
            month_spans[month] = {"start": SPRINT_START_COL + i, "end": SPRINT_START_COL + i}
        else:
            month_spans[month]["end"] = SPRINT_START_COL + i

    for col in range(1, FIXED_COLS + 1):
        cell = ws.cell(row=row, column=col)
        cell.fill = PatternFill("solid", start_color=COLOURS["header_bg"])

    for month, span in month_spans.items():
        if span["start"] == span["end"]:
            cell = ws.cell(row=row, column=span["start"], value=month)
        else:
            ws.merge_cells(
                start_row=row, start_column=span["start"],
                end_row=row, end_column=span["end"]
            )
            cell = ws.cell(row=row, column=span["start"], value=month)
        cell.font = Font(name="Arial", bold=True, size=10, color=COLOURS["header_fg"])
        cell.fill = PatternFill("solid", start_color="1F3864")
        cell.alignment = Alignment(horizontal="center", vertical="center")
    set_row_height(ws, row, 20)

    # ── Sprint header row ─────────────────────────────────────
    row = 3
    for col, label in enumerate(["ID", "Feature", "Estimate", "Priority", "Completion"], start=1):
        cell = ws.cell(row=row, column=col, value=label)
        style_subheader(cell)
        cell.alignment = Alignment(horizontal="center", vertical="center")

    for i, sprint in enumerate(SPRINTS):
        col = SPRINT_START_COL + i
        cell = ws.cell(row=row, column=col, value=sprint["name"])
        style_subheader(cell)
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    set_row_height(ws, row, 30)

    # ── Feature rows ──────────────────────────────────────────
    row = 4
    for i, feature in enumerate(sorted(FEATURES, key=lambda f: f["priority"])):
        alt = i % 2 == 1
        sched = schedule[feature["id"]]

        values = [
            feature["id"],
            feature["name"],
            feature["estimate"],
            feature["priority"],
            sched["end_date"].strftime("%d-%m-%Y") if sched["end_date"] else "Unscheduled",
        ]
        for col, val in enumerate(values, start=1):
            style_cell(
                ws.cell(row=row, column=col),
                align="left" if col == 2 else "center",
                alt_row=alt
            )
            ws.cell(row=row, column=col).value = val

        assigned_sprint = sched["sprint"]
        for j, sprint in enumerate(SPRINTS):
            col = SPRINT_START_COL + j
            cell = ws.cell(row=row, column=col)
            if sprint["name"] == assigned_sprint:
                style_gantt_block(cell, "Delivery")
            elif sprint["name"] < PROJECT_START_SPRINT:
                # Grey out pre-project sprints
                cell.fill = PatternFill("solid", start_color="EFEFEF")
                from src.utils import thin_border
                cell.border = thin_border()
            else:
                style_cell(cell, alt_row=alt)

        set_row_height(ws, row, 20)
        row += 1

    # ── Legend ────────────────────────────────────────────────
    row += 1
    ws.cell(row=row, column=1, value="Legend:").font = Font(name="Arial", bold=True, size=10)
    delivery_cell = ws.cell(row=row, column=2, value="Delivery")
    delivery_cell.font = Font(name="Arial", size=10, color="FFFFFF")
    delivery_cell.fill = PatternFill("solid", start_color=COLOURS["gantt_delivery"])
    delivery_cell.alignment = Alignment(horizontal="center", vertical="center")

    pre_cell = ws.cell(row=row, column=3, value="Pre-Project")
    pre_cell.font = Font(name="Arial", size=10, color="999999")
    pre_cell.fill = PatternFill("solid", start_color="EFEFEF")
    pre_cell.alignment = Alignment(horizontal="center", vertical="center")
    set_row_height(ws, row, 20)

    # ── Column Widths ─────────────────────────────────────────
    fixed_widths = [8, 28, 8, 9, 14]
    for i, width in enumerate(fixed_widths, start=1):
        set_col_width(ws, i, width)

    for j in range(len(SPRINTS)):
        set_col_width(ws, SPRINT_START_COL + j, 10)