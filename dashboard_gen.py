"""
Dashboard sheet generator for the consolidated patent portfolio.

Replicates the original dashboard layout and formatting, then appends
per-source breakdown tables for the enhanced view.
"""

from datetime import datetime
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side, numbers
from openpyxl.utils import get_column_letter

# ── Color palette (matching the original dashboards) ─────────────────────────

DARK_BLUE = '1F4E79'
MEDIUM_BLUE = '4472C4'
LIGHT_BLUE = '2E75B6'
GREEN_TEXT = '548235'
WHITE = 'FFFFFF'
LIGHT_GRAY = 'F2F2F2'
GREEN_BG = 'E2EFDA'
BLUE_TINT_BG = 'DEEBF7'
RED_TEXT = 'C00000'

# ── Reusable styles ──────────────────────────────────────────────────────────

FONT_TITLE = Font(name='Calibri', size=24, bold=True, color=DARK_BLUE)
FONT_SUBTITLE = Font(name='Calibri', size=12, color=MEDIUM_BLUE)
FONT_SECTION = Font(name='Calibri', size=14, bold=True, color=DARK_BLUE)
FONT_HEADER = Font(name='Calibri', size=11, bold=True, color=WHITE)
FONT_BIG_BLUE = Font(name='Calibri', size=28, bold=True, color=LIGHT_BLUE)
FONT_BIG_GREEN = Font(name='Calibri', size=28, bold=True, color=GREEN_TEXT)
FONT_NORMAL = Font(name='Calibri', size=11)
FONT_BOLD = Font(name='Calibri', size=11, bold=True)

FILL_HEADER = PatternFill(start_color=MEDIUM_BLUE, end_color=MEDIUM_BLUE, fill_type='solid')
FILL_GRAY = PatternFill(start_color=LIGHT_GRAY, end_color=LIGHT_GRAY, fill_type='solid')
FILL_GREEN = PatternFill(start_color=GREEN_BG, end_color=GREEN_BG, fill_type='solid')
FILL_BLUE_TINT = PatternFill(start_color=BLUE_TINT_BG, end_color=BLUE_TINT_BG, fill_type='solid')
FILL_WHITE = PatternFill(start_color=WHITE, end_color=WHITE, fill_type='solid')

ALIGN_CENTER = Alignment(horizontal='center', vertical='center')
ALIGN_CENTER_TOP = Alignment(horizontal='center')
ALIGN_LEFT = Alignment(horizontal='left')

THIN_BORDER = Border(
    left=Side(style='thin', color='D9D9D9'),
    right=Side(style='thin', color='D9D9D9'),
    top=Side(style='thin', color='D9D9D9'),
    bottom=Side(style='thin', color='D9D9D9'),
)

STATUS_VALUES = [
    'Granted',
    'PCT application filed',
    'Non provisional submitted',
    'Provisional submitted',
    'National phase application',
]

CATEGORIES = [
    'Comms', 'Compute', 'Sensing', 'Security',
    'Applications (combo of many of these)',
]

# ── Fixed row positions (used by both openpyxl builder and API writer) ────

ROW_NOA_DATA = 16          # NOA patent details: rows 16-20 (5 slots)
ROW_DEADLINES_TITLE = 22   # "Upcoming Deadlines" section title
ROW_DEADLINES_DATA = 24    # Deadline rows: 24-28 (5 slots)
ROW_PER_SOURCE_TITLE = 31  # "Per-Source Summary" section title
ROW_PER_SOURCE_DATA = 33   # Per-source rows: 33-35 (3 sources)
ROW_PER_CAT_TITLE = 38     # "Per-Source Category Breakdown" title
ROW_PER_CAT_DATA = 40      # Per-source category rows: 40-42 (3 sources)


# ── Helper functions ─────────────────────────────────────────────────────────

def _set_cell(ws, row, col, value, font=None, fill=None, alignment=None,
              number_format=None, border=None):
    cell = ws.cell(row=row, column=col, value=value)
    if font:
        cell.font = font
    if fill:
        cell.fill = fill
    if alignment:
        cell.alignment = alignment
    if number_format:
        cell.number_format = number_format
    if border:
        cell.border = border
    return cell


def _header_row(ws, row, col_start, headers, col_end=None):
    """Write a row of header cells with the blue header style."""
    for i, h in enumerate(headers):
        _set_cell(ws, row, col_start + i, h,
                  font=FONT_HEADER, fill=FILL_HEADER, alignment=ALIGN_CENTER_TOP)


def _pct(count, total):
    return count / total if total > 0 else 0


# ── Main dashboard builder ───────────────────────────────────────────────────

def build_dashboard(ws, stats, source_labels):
    """
    Build the full dashboard sheet.

    Parameters
    ----------
    ws : openpyxl Worksheet
    stats : dict from compute_stats()
    source_labels : list of source names, e.g. ['PIP', 'K&K', 'Metayage']
    """

    total = stats['total']
    sc = stats['status_counts']
    cc = stats['category_counts']
    per_source = stats['per_source']
    noa = stats['noa_patents']
    upcoming = stats['upcoming_deadlines']

    # ── Column widths ────────────────────────────────────────────────────
    ws.column_dimensions['A'].width = 4.7
    ws.column_dimensions['B'].width = 23
    ws.column_dimensions['C'].width = 14
    ws.column_dimensions['D'].width = 14
    ws.column_dimensions['E'].width = 22
    ws.column_dimensions['F'].width = 16
    ws.column_dimensions['G'].width = 14
    ws.column_dimensions['H'].width = 19
    ws.column_dimensions['I'].width = 22
    ws.column_dimensions['J'].width = 17
    ws.column_dimensions['K'].width = 15

    # ── Row 2: Title ─────────────────────────────────────────────────────
    ws.merge_cells('B2:G2')
    _set_cell(ws, 2, 2, 'Patent Portfolio Dashboard - Consolidated',
              font=FONT_TITLE, alignment=ALIGN_CENTER)
    ws.row_dimensions[2].height = 31.5

    # ── Row 3: Subtitle ──────────────────────────────────────────────────
    ws.merge_cells('B3:G3')
    today_str = datetime.now().strftime('%d-%b-%Y')
    _set_cell(ws, 3, 2, f'Live Summary - Last updated: {today_str}',
              font=FONT_SUBTITLE, alignment=ALIGN_CENTER)
    ws.row_dimensions[3].height = 15.75

    # ── Row 5: Category Breakdown header ─────────────────────────────────
    _set_cell(ws, 5, 9, 'Category Breakdown', font=FONT_SECTION)
    ws.row_dimensions[5].height = 18.75

    # ── Row 6: Summary headers ───────────────────────────────────────────
    summary_headers = [
        'Total Patents', 'Granted', 'PCT Filed',
        'Non-Provisional', 'Provisional', 'National Phase',
    ]
    _header_row(ws, 6, 2, summary_headers)
    _header_row(ws, 6, 9, ['Category', 'Count', 'Percentage'])

    # ── Row 7: Big summary numbers ───────────────────────────────────────
    ws.row_dimensions[7].height = 50.25

    big_values = [
        (total, FONT_BIG_BLUE, FILL_GRAY),
        (sc.get('Granted', 0), FONT_BIG_GREEN, FILL_GREEN),
        (sc.get('PCT application filed', 0), FONT_BIG_BLUE, FILL_GRAY),
        (sc.get('Non provisional submitted', 0), FONT_BIG_BLUE, FILL_GRAY),
        (sc.get('Provisional submitted', 0), FONT_BIG_BLUE, FILL_GRAY),
        (sc.get('National phase application', 0), FONT_BIG_BLUE, FILL_GRAY),
    ]
    for i, (val, font, fill) in enumerate(big_values):
        _set_cell(ws, 7, 2 + i, val, font=font, fill=fill, alignment=ALIGN_CENTER)

    # ── Rows 7-11: Category breakdown (right side) ──────────────────────
    cat_fills = [None, FILL_BLUE_TINT, FILL_WHITE, None, None]
    for idx, cat in enumerate(CATEGORIES):
        row = 7 + idx
        fill = cat_fills[idx] if idx < len(cat_fills) else None
        _set_cell(ws, row, 9, cat, font=FONT_NORMAL, fill=fill)
        _set_cell(ws, row, 10, cc.get(cat, 0),
                  font=FONT_NORMAL, fill=fill, alignment=ALIGN_CENTER_TOP)
        _set_cell(ws, row, 11, _pct(cc.get(cat, 0), total),
                  font=FONT_NORMAL, fill=fill, alignment=ALIGN_CENTER_TOP,
                  number_format='0%')

    # ── Row 10: Section headers ──────────────────────────────────────────
    _set_cell(ws, 10, 2, 'Status Breakdown', font=FONT_SECTION)
    ws.row_dimensions[10].height = 18.75

    ws.merge_cells('E10:G10')
    _set_cell(ws, 10, 5, '\u26a0\ufe0f Action Items Alert',
              font=Font(name='Calibri', size=14, bold=True, color=RED_TEXT))

    # ── Row 11: Status table + NOA alert headers ─────────────────────────
    _header_row(ws, 11, 2, ['Status', 'Count', 'Percentage'])
    ws.row_dimensions[11].height = 30.75

    ws.merge_cells('E11:G11')
    _set_cell(ws, 11, 5, 'Patents Ready for Grant - Notice of Allowance Issued',
              font=FONT_BOLD, fill=FILL_BLUE_TINT, alignment=ALIGN_CENTER_TOP)

    # ── Rows 12-16: Status breakdown ─────────────────────────────────────
    status_fills = [FILL_WHITE, FILL_BLUE_TINT, FILL_WHITE, FILL_BLUE_TINT, FILL_WHITE]
    ws.row_dimensions[12].height = 54.75

    for idx, status in enumerate(STATUS_VALUES):
        row = 12 + idx
        fill = status_fills[idx]
        _set_cell(ws, row, 2, status, font=FONT_NORMAL, fill=fill)
        _set_cell(ws, row, 3, sc.get(status, 0),
                  font=FONT_NORMAL, fill=fill, alignment=ALIGN_CENTER_TOP)
        _set_cell(ws, row, 4, _pct(sc.get(status, 0), total),
                  font=FONT_NORMAL, fill=fill, alignment=ALIGN_CENTER_TOP,
                  number_format='0%')

    # ── Row 12 (right): NOA count ────────────────────────────────────────
    ws.merge_cells('E12:G12')
    _set_cell(ws, 12, 5, len(noa),
              font=Font(name='Calibri', size=36, bold=True, color=LIGHT_BLUE),
              alignment=ALIGN_CENTER)

    # ── Row 14-17: NOA patent details ────────────────────────────────────
    ws.merge_cells('E14:G14')
    _set_cell(ws, 14, 5, 'Patents with Notice of Allowance Issued',
              font=FONT_BOLD, fill=FILL_BLUE_TINT, alignment=ALIGN_CENTER_TOP)

    _header_row(ws, 15, 5, ['Title', 'Deadline', 'Ref Number'])

    for i in range(5):
        row = ROW_NOA_DATA + i
        if i < len(noa[:5]):
            p = noa[i]
            _set_cell(ws, row, 5, p.get('Title', ''), font=FONT_NORMAL)
            _set_cell(ws, row, 6, p.get('Deadlines'),
                      font=FONT_NORMAL, number_format='dd-mmm-yyyy')
            _set_cell(ws, row, 7, p.get('Ref Number', 0), font=FONT_NORMAL)

    # ── Upcoming Deadlines (fixed position) ──────────────────────────────
    ws.merge_cells(f'B{ROW_DEADLINES_TITLE}:D{ROW_DEADLINES_TITLE}')
    _set_cell(ws, ROW_DEADLINES_TITLE, 2,
              '\U0001f4c5 Upcoming Deadlines (Next 5)', font=FONT_SECTION)
    ws.row_dimensions[ROW_DEADLINES_TITLE].height = 18.75

    _header_row(ws, ROW_DEADLINES_TITLE + 1, 2, ['Title', 'Deadline', 'Status'])

    for i in range(5):
        row = ROW_DEADLINES_DATA + i
        if i < len(upcoming[:5]):
            p = upcoming[i]
            _set_cell(ws, row, 2, p.get('Title', ''), font=FONT_NORMAL)
            _set_cell(ws, row, 3, p.get('Deadlines'),
                      font=FONT_NORMAL, number_format='dd-mmm-yyyy')
            _set_cell(ws, row, 4, p.get('Status', ''), font=FONT_NORMAL)
        else:
            if i == 0 and not upcoming:
                _set_cell(ws, row, 2, 'No upcoming deadlines', font=FONT_NORMAL)

    # ══════════════════════════════════════════════════════════════════════
    # ENHANCED: Per-Source Breakdown (fixed positions)
    # ══════════════════════════════════════════════════════════════════════

    # ── Per-Source Summary ────────────────────────────────────────────────
    _set_cell(ws, ROW_PER_SOURCE_TITLE, 2, 'Per-Source Summary', font=FONT_SECTION)

    src_summary_headers = [
        'Source', 'Total', 'Granted', 'PCT Filed',
        'Non-Provisional', 'Provisional', 'National Phase',
    ]
    _header_row(ws, ROW_PER_SOURCE_TITLE + 1, 2, src_summary_headers)

    for i, src in enumerate(source_labels):
        row = ROW_PER_SOURCE_DATA + i
        ps = per_source.get(src, {})
        ps_status = ps.get('status', {})
        fill = FILL_BLUE_TINT if i % 2 == 0 else FILL_WHITE

        _set_cell(ws, row, 2, src, font=FONT_BOLD, fill=fill)
        _set_cell(ws, row, 3, ps.get('total', 0),
                  font=FONT_NORMAL, fill=fill, alignment=ALIGN_CENTER_TOP)
        _set_cell(ws, row, 4, ps_status.get('Granted', 0),
                  font=FONT_NORMAL, fill=fill, alignment=ALIGN_CENTER_TOP)
        _set_cell(ws, row, 5, ps_status.get('PCT application filed', 0),
                  font=FONT_NORMAL, fill=fill, alignment=ALIGN_CENTER_TOP)
        _set_cell(ws, row, 6, ps_status.get('Non provisional submitted', 0),
                  font=FONT_NORMAL, fill=fill, alignment=ALIGN_CENTER_TOP)
        _set_cell(ws, row, 7, ps_status.get('Provisional submitted', 0),
                  font=FONT_NORMAL, fill=fill, alignment=ALIGN_CENTER_TOP)
        _set_cell(ws, row, 8, ps_status.get('National phase application', 0),
                  font=FONT_NORMAL, fill=fill, alignment=ALIGN_CENTER_TOP)

    # ── Per-Source Category Breakdown ─────────────────────────────────────
    _set_cell(ws, ROW_PER_CAT_TITLE, 2, 'Per-Source Category Breakdown',
              font=FONT_SECTION)

    cat_headers = ['Source'] + [c.split(' (')[0] if '(' in c else c for c in CATEGORIES]
    _header_row(ws, ROW_PER_CAT_TITLE + 1, 2, cat_headers)

    for i, src in enumerate(source_labels):
        row = ROW_PER_CAT_DATA + i
        ps = per_source.get(src, {})
        ps_cat = ps.get('category', {})
        fill = FILL_BLUE_TINT if i % 2 == 0 else FILL_WHITE

        _set_cell(ws, row, 2, src, font=FONT_BOLD, fill=fill)
        for j, cat in enumerate(CATEGORIES):
            _set_cell(ws, row, 3 + j, ps_cat.get(cat, 0),
                      font=FONT_NORMAL, fill=fill, alignment=ALIGN_CENTER_TOP)

