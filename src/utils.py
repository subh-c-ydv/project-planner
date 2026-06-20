from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

# ── Colour Palette ────────────────────────────────────────────
COLOURS = {
    "header_bg":      "2F5496",  # Dark blue
    "header_fg":      "FFFFFF",  # White
    "subheader_bg":   "D6E4F0",  # Light blue
    "subheader_fg":   "000000",  # Black
    "gantt_delivery": "2E75B6",  # Blue block — Delivery
    "gantt_techdebt": "ED7D31",  # Orange block — Tech Debt
    "gantt_innov":    "70AD47",  # Green block — Innovation
    "gantt_ops":      "FFC000",  # Amber block — Operational
    "alt_row":        "F2F7FB",  # Light blue-grey for alternating rows
    "border":         "BFBFBF",  # Light grey border
    "total_row":      "D9D9D9",  # Grey for totals
}

CATEGORY_COLOURS = {
    "Delivery":    COLOURS["gantt_delivery"],
    "Tech Debt":   COLOURS["gantt_techdebt"],
    "Innovation":  COLOURS["gantt_innov"],
    "Operational": COLOURS["gantt_ops"],
}

# ── Borders ───────────────────────────────────────────────────
def thin_border():
    side = Side(style="thin", color=COLOURS["border"])
    return Border(left=side, right=side, top=side, bottom=side)

# ── Style Helpers ─────────────────────────────────────────────
def style_header(cell, fg=None):
    cell.font = Font(name="Arial", bold=True, color=fg or COLOURS["header_fg"], size=11)
    cell.fill = PatternFill("solid", start_color=COLOURS["header_bg"])
    cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    cell.border = thin_border()

def style_subheader(cell):
    cell.font = Font(name="Arial", bold=True, color=COLOURS["subheader_fg"], size=10)
    cell.fill = PatternFill("solid", start_color=COLOURS["subheader_bg"])
    cell.alignment = Alignment(horizontal="left", vertical="center")
    cell.border = thin_border()

def style_cell(cell, bold=False, align="left", alt_row=False):
    cell.font = Font(name="Arial", bold=bold, size=10)
    cell.fill = PatternFill("solid", start_color=COLOURS["alt_row"] if alt_row else "FFFFFF")
    cell.alignment = Alignment(horizontal=align, vertical="center", wrap_text=True)
    cell.border = thin_border()

def style_total(cell):
    cell.font = Font(name="Arial", bold=True, size=10)
    cell.fill = PatternFill("solid", start_color=COLOURS["total_row"])
    cell.alignment = Alignment(horizontal="center", vertical="center")
    cell.border = thin_border()

def style_gantt_block(cell, category):
    colour = CATEGORY_COLOURS.get(category, "CCCCCC")
    cell.fill = PatternFill("solid", start_color=colour)
    cell.border = thin_border()

# ── Column Width Helper ───────────────────────────────────────
def set_col_width(ws, col_index, width):
    ws.column_dimensions[get_column_letter(col_index)].width = width

# ── Row Height Helper ─────────────────────────────────────────
def set_row_height(ws, row_index, height):
    ws.row_dimensions[row_index].height = height