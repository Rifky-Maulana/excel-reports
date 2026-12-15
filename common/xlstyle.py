"""Shared look for every workbook in this repo (see DESIGN.md). Built on xlsxwriter."""

FONT = "Calibri"
TEXT = "#1F2937"
MUTED = "#64748B"
ACCENT = "#1F5FBF"
INPUT_FILL = "#EFF6FF"
BAND = "#F8FAFC"
LINE = "#E5E7EB"
WARN = "#B91C1C"
WARN_SOFT = "#FEE2E2"
GREY = "#E5E7EB"

RUPIAH = '"Rp" #,##0'
INT = "#,##0"
INT_DASH = '#,##0;-#,##0;"–"'
DEC1 = "#,##0.0"
PCT = "0%"
DATE = "d mmm yyyy"


class Styles:
    """Cell formats, created once per workbook and cached by name."""

    def __init__(self, wb):
        self.wb = wb
        self._cache = {}

    def get(self, name, **extra):
        key = (name, tuple(sorted(extra.items())))
        if key not in self._cache:
            spec = {"font_name": FONT, "font_size": 11, "font_color": TEXT, "valign": "vcenter"}
            spec.update(BASE.get(name, {}))
            spec.update(extra)
            self._cache[key] = self.wb.add_format(spec)
        return self._cache[key]


BASE = {
    "body": {},
    "title": {"font_size": 16, "bold": True},
    "subtitle": {"font_color": MUTED},
    "section": {"font_size": 12, "bold": True},
    "header": {"bold": True, "font_color": "#FFFFFF", "bg_color": ACCENT, "text_wrap": True},
    "header_center": {"bold": True, "font_color": "#FFFFFF", "bg_color": ACCENT, "align": "center", "text_wrap": True},
    "header_num": {"bold": True, "font_color": "#FFFFFF", "bg_color": ACCENT, "align": "right", "text_wrap": True},
    "input": {"font_color": ACCENT, "bg_color": INPUT_FILL, "border": 1, "border_color": "#BFDBFE", "locked": False},
    "kpi_label": {"font_color": MUTED, "font_size": 10, "top": 1, "top_color": LINE},
    "kpi_value": {"font_size": 18, "bold": True},
    "kpi_warn": {"font_size": 18, "bold": True, "font_color": WARN},
    "total": {"bold": True, "top": 1, "top_color": TEXT},
    "muted": {"font_color": MUTED},
    "link": {"font_color": ACCENT, "underline": 1},
    "step_no": {"bold": True, "font_color": ACCENT, "align": "right"},
    "wrap": {"text_wrap": True, "valign": "top"},
}


def setup_sheet(ws, landscape=True):
    """Gridlines off, A4, fit to one page wide, narrow margin column A."""
    ws.hide_gridlines(2)
    ws.set_paper(9)
    if landscape:
        ws.set_landscape()
    ws.fit_to_pages(1, 0)
    ws.set_margins(left=0.4, right=0.4, top=0.5, bottom=0.5)
    ws.set_column(0, 0, 2)


def band_rows(ws, first_row, last_row, first_col, last_col, wb):
    """Light band on every other row (stays even after filtering is cleared)."""
    if last_row < first_row:
        return
    ws.conditional_format(
        first_row, first_col, last_row, last_col,
        {"type": "formula", "criteria": "=MOD(ROW(),2)=0",
         "format": wb.add_format({"bg_color": BAND})},
    )
