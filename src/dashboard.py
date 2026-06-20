from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.chart.label import DataLabelList

from src.config import SPRINTS, FEATURES, VELOCITY, TEAM_NAME, PROJECT_NAME, SPRINT_CAPACITY, PROJECT_START_SPRINT
from src.utils import (
    style_header, style_subheader, style_cell, style_total,
    set_col_width, set_row_height, COLOURS
)


def compute_schedule(features, sprints, sprint_capacity, project_start_sprint):
    schedule = {}
    remaining = {s["name"]: sprint_capacity.get(s["name"], 0) for s in sprints}
    active_sprints = [s["name"] for s in sprints if s["name"] >= project_start_sprint]

    for feature in sorted(features, key=lambda f: f["priority"]):
        points = feature["estimate"]
        scheduled = False
        for sprint_name in active_sprints:
            if remaining[sprint_name] >= points:
                remaining[sprint_name] -= points
                schedule[feature["id"]] = {
                    "sprint": sprint_name,
                    "end_date": next(s["end"] for s in sprints if s["name"] == sprint_name)
                }
                scheduled = True
                break
        if not scheduled:
            schedule[feature["id"]] = {"sprint": "Unscheduled", "end_date": None}

    return schedule


def build_dashboard(wb):
    ws = wb.create_sheet("Summary Dashboard")
    ws.sheet_view.showGridLines = False

    schedule = compute_schedule(FEATURES, SPRINTS, SPRINT_CAPACITY, PROJECT_START_SPRINT)

    completion_dates = [v["end_date"] for v in schedule.values() if v["end_date"]]
    project_end = max(completion_dates).strftime("%d-%m-%Y") if completion_dates else "TBD"

    sorted_features = sorted(FEATURES, key=lambda f: f["priority"])
    n = len(sorted_features)

    # ── Title ─────────────────────────────────────────────────
    ws.merge_cells("A1:F1")
    title = ws["A1"]
    title.value = f"{PROJECT_NAME} — {TEAM_NAME}"
    title.font = Font(name="Arial", bold=True, size=16, color=COLOURS["header_fg"])
    title.fill = PatternFill("solid", start_color=COLOURS["header_bg"])
    title.alignment = Alignment(horizontal="center", vertical="center")
    set_row_height(ws, 1, 40)

    ws.merge_cells("A2:F2")
    subtitle = ws["A2"]
    subtitle.value = (
        f"Velocity: {VELOCITY} pts/sprint   |   "
        f"Features: {n}   |   "
        f"Project Start: {PROJECT_START_SPRINT}   |   "
        f"Projected Completion: {project_end}"
    )
    subtitle.font = Font(name="Arial", size=10, color="555555")
    subtitle.alignment = Alignment(horizontal="center", vertical="center")
    set_row_height(ws, 2, 20)

    # ── Section 1: Feature Completion Table ───────────────────
    FEAT_TITLE_ROW = 4
    ws.merge_cells(f"A{FEAT_TITLE_ROW}:F{FEAT_TITLE_ROW}")
    hdr = ws[f"A{FEAT_TITLE_ROW}"]
    hdr.value = "Feature Completion"
    style_header(hdr)
    set_row_height(ws, FEAT_TITLE_ROW, 28)

    FEAT_HEADER_ROW = FEAT_TITLE_ROW + 1
    for col, label in enumerate(["ID", "Feature", "Estimate", "Priority", "Projected Completion", "Completion %"], start=1):
        cell = ws.cell(row=FEAT_HEADER_ROW, column=col, value=label)
        style_subheader(cell)
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    set_row_height(ws, FEAT_HEADER_ROW, 25)

    FEAT_DATA_START = FEAT_HEADER_ROW + 1

    for i, feature in enumerate(sorted_features):
        row = FEAT_DATA_START + i
        sched = schedule[feature["id"]]
        alt = i % 2 == 1
        values = [
            feature["id"],
            feature["name"],
            feature["estimate"],
            feature["priority"],
            sched["end_date"].strftime("%d-%m-%Y") if sched["end_date"] else "Unscheduled",
            feature["completion_pct"],
        ]
        for col, val in enumerate(values, start=1):
            cell = ws.cell(row=row, column=col, value=val)
            style_cell(cell, align="left" if col == 2 else "center", alt_row=alt)
        set_row_height(ws, row, 20)

    FEAT_DATA_END = FEAT_DATA_START + n - 1

    # ── Chart 1: Completion % per Feature (Bar) ───────────────
    bar = BarChart()
    bar.type = "col"
    bar.title = "Completion % per Feature"
    bar.x_axis.title = "Feature"
    bar.y_axis.title = "Completion %"
    bar.y_axis.scaling.min = 0
    bar.y_axis.scaling.max = 100
    bar.y_axis.numFmt = '0"%"'
    bar.y_axis.majorUnit = 25
    bar.style = 10
    bar.width = 18
    bar.height = 14
    bar.legend = None
    bar.gapWidth = 120

    bar_data = Reference(ws, min_col=6, min_row=FEAT_HEADER_ROW, max_row=FEAT_DATA_END)
    bar_cats = Reference(ws, min_col=2, min_row=FEAT_DATA_START, max_row=FEAT_DATA_END)
    bar.add_data(bar_data, titles_from_data=True)
    bar.set_categories(bar_cats)
    bar.series[0].graphicalProperties.solidFill = COLOURS["gantt_delivery"]
    bar.series[0].graphicalProperties.line.solidFill = COLOURS["gantt_delivery"]
    bar.series[0].dLbls = DataLabelList()
    bar.series[0].dLbls.showVal = True
    bar.series[0].dLbls.showLegendKey = False
    bar.series[0].dLbls.showCatName = False
    bar.series[0].dLbls.showSerName = False
    ws.add_chart(bar, f"H{FEAT_TITLE_ROW}")

    # ── Spacer ────────────────────────────────────────────────
    SPACER_ROW = FEAT_DATA_END + 2
    set_row_height(ws, SPACER_ROW, 15)

    # ── Section 2: Cumulative Completion Table ─────────────────
    CUM_TITLE_ROW = SPACER_ROW + 1
    ws.merge_cells(f"A{CUM_TITLE_ROW}:F{CUM_TITLE_ROW}")
    cum_hdr = ws[f"A{CUM_TITLE_ROW}"]
    cum_hdr.value = "Cumulative Completion by Story Points"
    style_header(cum_hdr)
    set_row_height(ws, CUM_TITLE_ROW, 28)

    CUM_HEADER_ROW = CUM_TITLE_ROW + 1
    for col, label in enumerate(["ID", "Feature", "Estimate", "Completed Effort", "Cumulative Points", "Cumulative %"], start=1):
        cell = ws.cell(row=CUM_HEADER_ROW, column=col, value=label)
        style_subheader(cell)
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    set_row_height(ws, CUM_HEADER_ROW, 25)

    CUM_DATA_START = CUM_HEADER_ROW + 1

    for i, feature in enumerate(sorted_features):
        row = CUM_DATA_START + i
        alt = i % 2 == 1
        feat_row = FEAT_DATA_START + i

        # ID
        style_cell(ws.cell(row=row, column=1, value=feature["id"]), align="center", alt_row=alt)

        # Feature name
        style_cell(ws.cell(row=row, column=2, value=feature["name"]), align="left", alt_row=alt)

        # Estimate
        style_cell(ws.cell(row=row, column=3, value=feature["estimate"]), align="center", alt_row=alt)

        # Completed Effort = Estimate × Completion % ÷ 100
        cell_d = ws.cell(row=row, column=4, value=f"=C{row}*(F{feat_row}/100)")
        style_cell(cell_d, align="center", alt_row=alt)

        # Cumulative Points = running SUM of Completed Effort
        cell_e = ws.cell(row=row, column=5, value=f"=SUM($D${CUM_DATA_START}:D{row})")
        style_cell(cell_e, align="center", alt_row=alt)

        # Cumulative % = Cumulative Points ÷ Total Estimate × 100
        total_est_range = f"$C${CUM_DATA_START}:$C${CUM_DATA_START + n - 1}"
        cell_f = ws.cell(row=row, column=6, value=f"=ROUND(E{row}/SUM({total_est_range})*100,1)")
        style_cell(cell_f, align="center", alt_row=alt)

        set_row_height(ws, row, 20)

    CUM_DATA_END = CUM_DATA_START + n - 1

    # ── Totals row ────────────────────────────────────────────
    TOTALS_ROW = CUM_DATA_END + 1
    for col in range(1, 7):
        style_total(ws.cell(row=TOTALS_ROW, column=col))

    ws.cell(row=TOTALS_ROW, column=2).value = "TOTAL"
    ws.cell(row=TOTALS_ROW, column=3).value = f"=SUM(C{CUM_DATA_START}:C{CUM_DATA_END})"
    ws.cell(row=TOTALS_ROW, column=4).value = f"=SUM(D{CUM_DATA_START}:D{CUM_DATA_END})"
    ws.cell(row=TOTALS_ROW, column=5).value = f"=D{TOTALS_ROW}"
    ws.cell(row=TOTALS_ROW, column=6).value = f"=ROUND(D{TOTALS_ROW}/C{TOTALS_ROW}*100,1)"
    set_row_height(ws, TOTALS_ROW, 22)

    # ── Chart 2: Cumulative Completion % (Line) ───────────────
    line = LineChart()
    line.title = "Cumulative Completion % (Burnup)"
    line.y_axis.title = "Cumulative %"
    line.x_axis.title = "Feature"
    line.y_axis.scaling.min = 0
    line.y_axis.scaling.max = 100
    line.y_axis.numFmt = '0"%"'
    line.y_axis.majorUnit = 25
    line.style = 10
    line.width = 18
    line.height = 14
    line.legend = None

    line_data = Reference(ws, min_col=6, min_row=CUM_HEADER_ROW, max_row=CUM_DATA_END)
    line_cats = Reference(ws, min_col=2, min_row=CUM_DATA_START, max_row=CUM_DATA_END)
    line.add_data(line_data, titles_from_data=True)
    line.set_categories(line_cats)
    line.series[0].graphicalProperties.line.solidFill = COLOURS["gantt_delivery"]
    line.series[0].graphicalProperties.line.width = 25000
    line.series[0].dLbls = DataLabelList()
    line.series[0].dLbls.showVal = True
    line.series[0].dLbls.showLegendKey = False
    line.series[0].dLbls.showCatName = False
    line.series[0].dLbls.showSerName = False

    ws.add_chart(line, f"H{CUM_TITLE_ROW}")

    # ── Column Widths ─────────────────────────────────────────
    col_widths = [8, 32, 10, 16, 18, 14]
    for i, width in enumerate(col_widths, start=1):
        set_col_width(ws, i, width)