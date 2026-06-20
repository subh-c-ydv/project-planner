from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.formatting.rule import ColorScaleRule, CellIsRule, FormulaRule
from openpyxl.styles.differential import DifferentialStyle
from openpyxl.utils import get_column_letter

from src.utils import (
    style_header, style_subheader, style_cell, style_total,
    set_col_width, set_row_height, COLOURS
)
from src.config import TEAM_NAME, PROJECT_NAME

# ── Sample Risks ──────────────────────────────────────────────
SAMPLE_RISKS = [
    {
        "id": "R01",
        "description": "Key developer unavailable mid-project due to illness or resignation",
        "probability": 3,
        "impact": 5,
        "owner": "Programme Manager",
        "mitigation": "Cross-train team members; maintain up-to-date documentation",
        "status": "Open",
    },
    {
        "id": "R02",
        "description": "Database refactor takes longer than estimated, blocking downstream features",
        "probability": 4,
        "impact": 4,
        "owner": "Tech Lead",
        "mitigation": "Timebox refactor to 2 sprints; descope if overrunning",
        "status": "Open",
    },
    {
        "id": "R03",
        "description": "Third-party API integration delayed by vendor",
        "probability": 3,
        "impact": 4,
        "owner": "Product Owner",
        "mitigation": "Identify fallback mock API; escalate vendor SLA early",
        "status": "Open",
    },
    {
        "id": "R04",
        "description": "Audit logging requirements expand scope after sprint planning",
        "probability": 2,
        "impact": 3,
        "owner": "Programme Manager",
        "mitigation": "Lock requirements before sprint start; change control process in place",
        "status": "Open",
    },
    {
        "id": "R05",
        "description": "AI Recommendation Engine performance below acceptable threshold",
        "probability": 3,
        "impact": 3,
        "owner": "Tech Lead",
        "mitigation": "Define minimum viable accuracy metric upfront; plan fallback rules-based engine",
        "status": "Open",
    },
    {
        "id": "R06",
        "description": "Payment gateway compliance review extends timeline",
        "probability": 2,
        "impact": 5,
        "owner": "Product Owner",
        "mitigation": "Engage compliance team in Sprint 1; allow buffer sprint before go-live",
        "status": "Open",
    },
]

# ── Column index constants ─────────────────────────────────────
COL_ID          = 1
COL_DESC        = 2
COL_PROB        = 3
COL_IMPACT      = 4
COL_SCORE       = 5
COL_RAG         = 6
COL_OWNER       = 7
COL_MITIGATION  = 8
COL_STATUS      = 9
TOTAL_COLS      = 9
DATA_START_ROW  = 6


def build_risk_log(wb):
    ws = wb.create_sheet("Risk Log")
    ws.sheet_view.showGridLines = False

    # ── Title ─────────────────────────────────────────────────
    ws.merge_cells(f"A1:{get_column_letter(TOTAL_COLS)}1")
    title = ws["A1"]
    title.value = f"Risk Log — {PROJECT_NAME} — {TEAM_NAME}"
    title.font = Font(name="Arial", bold=True, size=16, color=COLOURS["header_fg"])
    title.fill = PatternFill("solid", start_color=COLOURS["header_bg"])
    title.alignment = Alignment(horizontal="center", vertical="center")
    set_row_height(ws, 1, 40)

    # ── Subtitle ──────────────────────────────────────────────
    ws.merge_cells(f"A2:{get_column_letter(TOTAL_COLS)}2")
    sub = ws["A2"]
    sub.value = "Score = Probability × Impact   |   Red ≥ 15   |   Amber ≥ 8   |   Green < 8   |   Edit P & I directly — Score and RAG update automatically"
    sub.font = Font(name="Arial", size=10, color="555555")
    sub.alignment = Alignment(horizontal="center", vertical="center")
    set_row_height(ws, 2, 20)

    # ── Column Headers ────────────────────────────────────────
    row = 4
    headers = [
        "ID", "Description", "Probability\n(1–5)",
        "Impact\n(1–5)", "Score", "RAG",
        "Owner", "Mitigation", "Status"
    ]
    for col, label in enumerate(headers, start=1):
        cell = ws.cell(row=row, column=col, value=label)
        style_subheader(cell)
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    set_row_height(ws, row, 30)

    # ── Risk Rows ─────────────────────────────────────────────
    for i, risk in enumerate(SAMPLE_RISKS):
        row = DATA_START_ROW + i
        alt = i % 2 == 1

        prob_col = get_column_letter(COL_PROB)
        impact_col = get_column_letter(COL_IMPACT)
        score_col = get_column_letter(COL_SCORE)

        values = {
            COL_ID:         risk["id"],
            COL_DESC:       risk["description"],
            COL_PROB:       risk["probability"],
            COL_IMPACT:     risk["impact"],
            COL_SCORE:      f"={prob_col}{row}*{impact_col}{row}",
            COL_RAG:        f'=IF({score_col}{row}>=15,"Red",IF({score_col}{row}>=8,"Amber","Green"))',
            COL_OWNER:      risk["owner"],
            COL_MITIGATION: risk["mitigation"],
            COL_STATUS:     risk["status"],
        }

        for col, val in values.items():
            cell = ws.cell(row=row, column=col, value=val)
            style_cell(
                cell,
                align="left" if col in [COL_DESC, COL_OWNER, COL_MITIGATION] else "center",
                alt_row=alt
            )

        set_row_height(ws, row, 40)

    # ── Conditional Formatting for RAG column ─────────────────
    last_data_row = DATA_START_ROW + len(SAMPLE_RISKS) - 1
    rag_range = f"{get_column_letter(COL_RAG)}{DATA_START_ROW}:{get_column_letter(COL_RAG)}{last_data_row}"

    red_font   = Font(name="Arial", bold=True, color="FFFFFF")
    amber_font = Font(name="Arial", bold=True, color="FFFFFF")
    green_font = Font(name="Arial", bold=True, color="FFFFFF")

    red_fill   = PatternFill(start_color="FF0000", end_color="FF0000", fill_type="solid")
    amber_fill = PatternFill(start_color="FFC000", end_color="FFC000", fill_type="solid")
    green_fill = PatternFill(start_color="70AD47", end_color="70AD47", fill_type="solid")

    ws.conditional_formatting.add(rag_range, CellIsRule(
        operator="equal", formula=['"Red"'],
        font=red_font, fill=red_fill
    ))
    ws.conditional_formatting.add(rag_range, CellIsRule(
        operator="equal", formula=['"Amber"'],
        font=amber_font, fill=amber_fill
    ))
    ws.conditional_formatting.add(rag_range, CellIsRule(
        operator="equal", formula=['"Green"'],
        font=green_font, fill=green_fill
    ))

    # ── Summary Footer ────────────────────────────────────────
    row = last_data_row + 2
    ws.cell(row=row, column=1, value="Risk Summary").font = Font(name="Arial", bold=True, size=10)

    row += 1
    rag_labels = [("Red", "FF0000"), ("Amber", "FFC000"), ("Green", "70AD47")]
    rag_col = get_column_letter(COL_RAG)

    for rag_label, colour in rag_labels:
        label_cell = ws.cell(row=row, column=1, value=rag_label)
        label_cell.font = Font(name="Arial", bold=True, color="FFFFFF", size=10)
        label_cell.fill = PatternFill("solid", start_color=colour)
        label_cell.alignment = Alignment(horizontal="center", vertical="center")

        count_cell = ws.cell(
            row=row, column=2,
            value=f'=COUNTIF({rag_col}{DATA_START_ROW}:{rag_col}{last_data_row},"{rag_label}")'
        )
        style_total(count_cell)
        set_row_height(ws, row, 20)
        row += 1

    # ── Column Widths ─────────────────────────────────────────
    col_widths = [6, 40, 14, 12, 8, 8, 20, 45, 10]
    for i, width in enumerate(col_widths, start=1):
        set_col_width(ws, i, width)