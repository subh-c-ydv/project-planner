from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.chart.label import DataLabelList

from src.config import (
    SPRINTS, FEATURES, VELOCITY, TEAM_NAME, PROJECT_NAME,
    PROJECT_START_SPRINT, TEAM_SIZE, TEAM_CALENDAR, SPRINT_CAPACITY
)
from src.utils import (
    style_header, style_subheader, style_cell, style_total,
    set_col_width, set_row_height, COLOURS
)

ACTIVE_START = "SprintW1819"
ACTIVE_PRIORITY_THRESHOLD = 3  # used by project_plan.py for colour coding


def compute_schedule(features, sprints, project_start_sprint):

    ACTIVE_CAPACITY_SPLIT = 2/3
    SLOWBURNER_CAPACITY_SPLIT = 1/3
    ACTIVE_PRIORITY_BANDS = [1, 2, 3]  # sequential — finish P1 before P2 before P3

    active_sprints = [s for s in sprints if s["name"] >= ACTIVE_START]

    # Remaining points per feature factoring in completion %
    feature_remaining = {}
    for f in features:
        completion = f.get("completion_pct", 0)
        if completion >= 100:
            feature_remaining[f["id"]] = 0.0
        else:
            feature_remaining[f["id"]] = float(f["estimate"]) * (1 - completion / 100)

    feature_start = {}
    schedule = {}
    sorted_features = sorted(features, key=lambda f: f["priority"])

    # Mark completed and zero-point features immediately
    for feature in sorted_features:
        fid = feature["id"]
        if feature.get("completion_pct", 0) >= 100:
            schedule[fid] = {
                "start_sprint": None,
                "end_sprint": "Complete",
                "end_date": None,
            }
        elif feature.get("estimate", 0) == 0:
            first_sprint = next(
                (s for s in sprints if s["name"] == ACTIVE_START), sprints[0]
            )
            schedule[fid] = {
                "start_sprint": ACTIVE_START,
                "end_sprint": ACTIVE_START,
                "end_date": first_sprint["end"],
            }

    # Split features into active bands and slow burners
    active_features = [
        f for f in sorted_features
        if f["priority"] in ACTIVE_PRIORITY_BANDS
        and f["id"] not in schedule
    ]
    slowburner_features = [
        f for f in sorted_features
        if f["priority"] not in ACTIVE_PRIORITY_BANDS
        and f["id"] not in schedule
    ]

    for sprint in active_sprints:
        sname = sprint["name"]
        avail = TEAM_CALENDAR.get(sname, 1.0)
        total_velocity = VELOCITY * avail

        # Check if all active work is done
        active_remaining = [f for f in active_features if f["id"] not in schedule]
        all_active_done = len(active_remaining) == 0

        if all_active_done:
            # Full capacity to slow burners
            active_velocity = 0
            slowburner_velocity = total_velocity
        else:
            active_velocity = total_velocity * ACTIVE_CAPACITY_SPLIT
            slowburner_velocity = total_velocity * SLOWBURNER_CAPACITY_SPLIT

        # ── Pass 1: Active work — sequential P1 → P2 → P3 ────
        if active_velocity > 0:
            # Find the current active priority band
            # Only work on the lowest numbered priority that still has work
            current_band = None
            for band in ACTIVE_PRIORITY_BANDS:
                band_features = [
                    f for f in active_features
                    if f["priority"] == band and f["id"] not in schedule
                ]
                if band_features:
                    current_band = band
                    break

            if current_band is not None:
                band_features = [
                    f for f in active_features
                    if f["priority"] == current_band and f["id"] not in schedule
                ]

                # Weight by estimate within the band
                weights = {}
                for f in band_features:
                    weights[f["id"]] = feature_remaining[f["id"]]

                total_weight = sum(weights.values())

                for f in band_features:
                    fid = f["id"]
                    share = weights[fid] / total_weight if total_weight > 0 else 1 / len(band_features)
                    cap = active_velocity * share

                    if cap <= 0:
                        continue

                    if fid not in feature_start:
                        feature_start[fid] = sname

                    work = min(feature_remaining[fid], cap)
                    feature_remaining[fid] -= work

                    if feature_remaining[fid] <= 0:
                        schedule[fid] = {
                            "start_sprint": feature_start[fid],
                            "end_sprint": sname,
                            "end_date": sprint["end"],
                        }

        # ── Pass 2: Slow burners — weighted by priority and estimate ──
        if slowburner_velocity > 0:
            in_progress_slow = [
                f for f in slowburner_features
                if f["id"] not in schedule
            ]

            if in_progress_slow:
                sb_weights = {}
                for f in in_progress_slow:
                    priority_inv = 1 / f["priority"]
                    remaining = feature_remaining[f["id"]]
                    sb_weights[f["id"]] = priority_inv * remaining

                sb_total_weight = sum(sb_weights.values())

                for f in in_progress_slow:
                    fid = f["id"]
                    share = sb_weights[fid] / sb_total_weight if sb_total_weight > 0 else 1 / len(in_progress_slow)
                    cap = slowburner_velocity * share

                    if cap <= 0:
                        continue

                    if fid not in feature_start:
                        feature_start[fid] = sname

                    work = min(feature_remaining[fid], cap)
                    feature_remaining[fid] -= work

                    if feature_remaining[fid] <= 0:
                        schedule[fid] = {
                            "start_sprint": feature_start[fid],
                            "end_sprint": sname,
                            "end_date": sprint["end"],
                        }

    # Mark anything unfinished
    for feature in features:
        fid = feature["id"]
        if fid not in schedule:
            schedule[fid] = {
                "start_sprint": feature_start.get(fid),
                "end_sprint": "Unscheduled",
                "end_date": None,
            }

    return schedule, {}


def build_dashboard(wb):
    ws = wb.create_sheet("Summary Dashboard")
    ws.sheet_view.showGridLines = False

    schedule, _ = compute_schedule(FEATURES, SPRINTS, PROJECT_START_SPRINT)

    completion_dates = [
        v["end_date"] for v in schedule.values()
        if v["end_date"] and v["end_sprint"] not in ["Complete", "Unscheduled"]
    ]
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
        f"Team Size: {TEAM_SIZE}   |   "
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

        end_sprint = sched["end_sprint"]
        if end_sprint == "Complete":
            end_date_str = "Complete"
        elif sched["end_date"]:
            end_date_str = sched["end_date"].strftime("%d-%m-%Y")
        else:
            end_date_str = "Unscheduled"

        values = [
            feature["id"],
            feature["name"],
            feature["estimate"],
            feature["priority"],
            end_date_str,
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

        style_cell(ws.cell(row=row, column=1, value=feature["id"]), align="center", alt_row=alt)
        style_cell(ws.cell(row=row, column=2, value=feature["name"]), align="left", alt_row=alt)
        style_cell(ws.cell(row=row, column=3, value=feature["estimate"]), align="center", alt_row=alt)

        cell_d = ws.cell(row=row, column=4, value=f"=C{row}*(F{feat_row}/100)")
        style_cell(cell_d, align="center", alt_row=alt)

        cell_e = ws.cell(row=row, column=5, value=f"=SUM($D${CUM_DATA_START}:D{row})")
        style_cell(cell_e, align="center", alt_row=alt)

        total_est_range = f"$C${CUM_DATA_START}:$C${CUM_DATA_START + n - 1}"
        cell_f = ws.cell(row=row, column=6, value=f"=ROUND(E{row}/SUM({total_est_range})*100,1)")
        style_cell(cell_f, align="center", alt_row=alt)

        set_row_height(ws, row, 20)

    CUM_DATA_END = CUM_DATA_START + n - 1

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
    col_widths = [8, 32, 10, 10, 20, 14]
    for i, width in enumerate(col_widths, start=1):
        set_col_width(ws, i, width)