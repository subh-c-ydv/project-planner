from openpyxl.styles import Font, PatternFill, Alignment
from src.utils import (
    style_header, style_subheader, style_cell, style_total,
    set_col_width, set_row_height, COLOURS
)
from src.config import FEATURES, TEAM_NAME, SPRINTS, SPRINT_CAPACITY, PROJECT_START_SPRINT
from src.dashboard import compute_schedule


def build_dependency_mapper(wb):
    ws = wb.create_sheet("Dependency Mapper")
    ws.sheet_view.showGridLines = False

    schedule = compute_schedule(FEATURES, SPRINTS, SPRINT_CAPACITY, PROJECT_START_SPRINT)

    # Build a lookup by feature id
    feature_map = {f["id"]: f for f in FEATURES}

    # ── Title ─────────────────────────────────────────────────
    total_cols = max(10, len(FEATURES) + 4)
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=total_cols)
    title = ws.cell(row=1, column=1, value=f"Dependency Mapper — {TEAM_NAME}")
    title.font = Font(name="Arial", bold=True, size=16, color=COLOURS["header_fg"])
    title.fill = PatternFill("solid", start_color=COLOURS["header_bg"])
    title.alignment = Alignment(horizontal="center", vertical="center")
    set_row_height(ws, 1, 40)

    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=total_cols)
    sub = ws.cell(row=2, column=1, value="'X' indicates the row feature depends on the column feature")
    sub.font = Font(name="Arial", size=10, color="555555")
    sub.alignment = Alignment(horizontal="center", vertical="center")
    set_row_height(ws, 2, 20)

    # ── Section 1: Dependency Table ───────────────────────────
    row = 4
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=total_cols)
    hdr = ws.cell(row=row, column=1, value="Dependency Table")
    style_header(hdr)
    set_row_height(ws, row, 28)

    row += 1
    headers = ["ID", "Feature", "Category", "Sprint", "Depends On", "Blocked By (IDs)", "Status"]
    for col, label in enumerate(headers, start=1):
        cell = ws.cell(row=row, column=col, value=label)
        style_subheader(cell)
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    set_row_height(ws, row, 25)

    row += 1
    for i, feature in enumerate(sorted(FEATURES, key=lambda f: f["priority"])):
        alt = i % 2 == 1
        sched = schedule[feature["id"]]
        deps = feature["dependencies"]

        # Determine if this feature is blocked (any dependency unscheduled)
        blocked = any(
            schedule.get(d, {}).get("sprint") == "Unscheduled"
            for d in deps
        )
        status = "Blocked" if blocked else ("Has Dependencies" if deps else "Free")

        values = [
            feature["id"],
            feature["name"],
            feature["category"],
            sched["sprint"],
            ", ".join(deps) if deps else "—",
            ", ".join(
                f"{d} ({feature_map[d]['name']})"
                for d in deps if d in feature_map
            ) if deps else "—",
            status,
        ]

        for col, val in enumerate(values, start=1):
            cell = ws.cell(row=row, column=col, value=val)

            if col == 7:  # Status column — colour coded
                cell.font = Font(name="Arial", bold=True, size=10, color="FFFFFF")
                if status == "Blocked":
                    cell.fill = PatternFill("solid", start_color="FF0000")
                elif status == "Has Dependencies":
                    cell.fill = PatternFill("solid", start_color="FFC000")
                else:
                    cell.fill = PatternFill("solid", start_color="70AD47")
                cell.alignment = Alignment(horizontal="center", vertical="center")
            else:
                style_cell(
                    cell,
                    align="left" if col == 2 else "center",
                    alt_row=alt
                )

        set_row_height(ws, row, 20)
        row += 1

    # ── Section 2: Dependency Matrix ──────────────────────────
    row += 2
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=total_cols)
    hdr2 = ws.cell(row=row, column=1, value="Dependency Matrix  (row depends on column)")
    style_header(hdr2)
    set_row_height(ws, row, 28)

    row += 1
    feature_ids = [f["id"] for f in sorted(FEATURES, key=lambda f: f["priority"])]
    MATRIX_START_COL = 2

    # Corner label
    corner = ws.cell(row=row, column=1, value="Feature \\ Depends On →")
    style_subheader(corner)
    corner.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    # Column headers (feature IDs across the top)
    for j, fid in enumerate(feature_ids):
        col = MATRIX_START_COL + j
        cell = ws.cell(row=row, column=col, value=fid)
        style_subheader(cell)
        cell.alignment = Alignment(horizontal="center", vertical="center")
        set_col_width(ws, col, 6)
    set_row_height(ws, row, 25)

    row += 1
    for i, fid in enumerate(feature_ids):
        feature = feature_map[fid]
        alt = i % 2 == 1

        # Row label
        label_cell = ws.cell(row=row, column=1, value=fid)
        style_cell(label_cell, align="center", alt_row=alt)

        # Matrix cells
        for j, col_fid in enumerate(feature_ids):
            col = MATRIX_START_COL + j
            cell = ws.cell(row=row, column=col)

            if col_fid in feature["dependencies"]:
                # Dependency exists — filled X
                cell.value = "X"
                cell.font = Font(name="Arial", bold=True, size=10, color="FFFFFF")
                cell.fill = PatternFill("solid", start_color=COLOURS["header_bg"])
                cell.alignment = Alignment(horizontal="center", vertical="center")
            elif fid == col_fid:
                # Diagonal — grey out
                cell.fill = PatternFill("solid", start_color="D9D9D9")
            else:
                style_cell(cell, align="center", alt_row=alt)

        set_row_height(ws, row, 18)
        row += 1

    # ── Column Widths (table section) ─────────────────────────
    set_col_width(ws, 1, 10)
    col_widths = [10, 28, 14, 10, 14, 40, 16]
    for i, width in enumerate(col_widths, start=1):
        set_col_width(ws, i, width)