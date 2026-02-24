import json
import os
import time
import logging
from io import BytesIO
from datetime import datetime, timedelta
from collections import Counter

import openpyxl
from openpyxl.styles import Font
from openpyxl.worksheet.table import Table, TableStyleInfo
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.utils import get_column_letter

from dashboard_gen import (
    build_dashboard, STATUS_VALUES, CATEGORIES,
    ROW_NOA_DATA, ROW_DEADLINES_DATA,
    ROW_PER_SOURCE_DATA, ROW_PER_CAT_DATA,
)

logger = logging.getLogger(__name__)

PATENT_COLUMNS = [
    'Title', 'Status', 'Category', 'Action Items', 'Deadlines',
    'Published Date', 'Ref Number', 'Doc Rep', 'Link to Published Patent',
]

DROPDOWN_STATUS = [
    'Granted', 'PCT application filed', 'PCT Via Non provisional',
    'Non provisional submitted', 'Provisional submitted',
    'National phase application',
]
DROPDOWN_CATEGORY = [
    'Comms', 'Compute', 'Sensing', 'Security',
    'Applications (combo of many of these)',
]
DROPDOWN_ACTION_ITEMS = [
    'Final office action', 'Issue fee', 'Maintenance fee',
    'Non final action', 'Notice of allowance issued',
    'Response to PCT objection',
]


# ══════════════════════════════════════════════════════════════════════════════
# Config loaders
# ══════════════════════════════════════════════════════════════════════════════

def load_config(config_path='config.json'):
    with open(config_path, 'r', encoding='utf-8') as f:
        return json.load(f)


def load_env_config():
    """Load OneDrive config from .env. Returns None if missing."""
    from dotenv import load_dotenv
    load_dotenv()

    client_id = os.getenv('AZURE_CLIENT_ID')
    tenant_id = os.getenv('AZURE_TENANT_ID')
    client_secret = os.getenv('AZURE_CLIENT_SECRET')

    if not all([client_id, tenant_id, client_secret]):
        return None

    sources = []
    for i in range(1, 20):
        link = os.getenv(f'EXCEL_SOURCE_{i}')
        label = os.getenv(f'EXCEL_LABEL_{i}')
        if link and label:
            sources.append({'link': link, 'label': label})
        else:
            break

    output_link = os.getenv('EXCEL_OUTPUT')
    if not sources or not output_link:
        return None

    return {
        'azure': {
            'client_id': client_id,
            'tenant_id': tenant_id,
            'client_secret': client_secret,
        },
        'sources': sources,
        'output_link': output_link,
        'poll_interval': int(os.getenv('POLL_INTERVAL_SECONDS', '30')),
    }


# ══════════════════════════════════════════════════════════════════════════════
# Date helpers (Graph API returns Excel serial numbers for date cells)
# ══════════════════════════════════════════════════════════════════════════════

_EXCEL_EPOCH = datetime(1899, 12, 30)


def _serial_to_datetime(val):
    """Convert an Excel serial number to a datetime, or pass through."""
    if val is None or val == '':
        return None
    if isinstance(val, (int, float)):
        return _EXCEL_EPOCH + timedelta(days=val)
    return val


def _datetime_to_serial(val):
    """Convert a datetime to an Excel serial number for API writes."""
    if val is None:
        return ''
    if isinstance(val, datetime):
        return (val - _EXCEL_EPOCH).days
    return val


def _format_date_str(val):
    """Format a date value to a readable string for dashboard display."""
    if val is None or val == '':
        return ''
    if isinstance(val, (int, float)):
        val = _EXCEL_EPOCH + timedelta(days=val)
    if isinstance(val, datetime):
        return val.strftime('%d-%b-%Y')
    return str(val)


# ══════════════════════════════════════════════════════════════════════════════
# Source reading
# ══════════════════════════════════════════════════════════════════════════════

def read_source_local(path, label, max_retries=3, retry_delay=2):
    """Read Patents sheet from a local file."""
    for attempt in range(max_retries):
        try:
            wb = openpyxl.load_workbook(path, data_only=True)
            break
        except PermissionError:
            if attempt < max_retries - 1:
                logger.warning(f"File locked: {path}, retrying ({attempt+1}/{max_retries})")
                time.sleep(retry_delay)
                retry_delay *= 2
            else:
                raise

    ws = wb['Patents']
    headers = [c.value for c in next(ws.iter_rows(min_row=1, max_row=1, max_col=9))]
    patents = []
    for row in ws.iter_rows(min_row=2, max_col=9, values_only=True):
        if row[0] is None:
            continue
        patent = {'Source': label}
        for i, h in enumerate(headers):
            patent[h] = row[i]
        patents.append(patent)
    wb.close()
    return patents


def _parse_api_rows(rows, label):
    """Convert Graph API worksheet rows (2D array) into patent dicts."""
    if not rows or len(rows) < 2:
        return []
    headers = rows[0][:9]
    patents = []
    for row in rows[1:]:
        if not row or not row[0] or row[0] == '':
            continue
        patent = {'Source': label}
        for i, h in enumerate(headers):
            val = row[i] if i < len(row) else None
            if val == '':
                val = None
            if h in ('Deadlines', 'Published Date'):
                val = _serial_to_datetime(val)
            patent[h] = val
        patents.append(patent)
    return patents


def read_source_api(client, link, label):
    """Read Patents sheet from OneDrive via Excel API (no download)."""
    rows = client.read_sheet_data(link, 'Patents')
    return _parse_api_rows(rows, label)


def combine_sources_local(config):
    all_patents = []
    for source in config['sources']:
        try:
            patents = read_source_local(source['path'], source['label'])
            logger.info(f"Read {len(patents)} patents from {source['label']}")
            all_patents.extend(patents)
        except Exception as e:
            logger.error(f"Failed to read {source['label']}: {e}")
    return all_patents


def combine_sources_onedrive(env_config, client):
    """Read patent data from all OneDrive sources via Excel API."""
    all_patents = []
    for source in env_config['sources']:
        try:
            patents = read_source_api(client, source['link'], source['label'])
            logger.info(f"Read {len(patents)} patents from {source['label']} (API)")
            all_patents.extend(patents)
        except Exception as e:
            logger.error(f"Failed to read {source['label']} from OneDrive: {e}")
    return all_patents


# ══════════════════════════════════════════════════════════════════════════════
# Stats
# ══════════════════════════════════════════════════════════════════════════════

def compute_stats(patents, source_labels):
    total = len(patents)

    status_counts = Counter()
    for s in STATUS_VALUES:
        status_counts[s] = sum(1 for p in patents if p.get('Status') == s)

    category_counts = Counter()
    for c in CATEGORIES:
        category_counts[c] = sum(1 for p in patents if p.get('Category') == c)

    per_source = {}
    for src in source_labels:
        src_patents = [p for p in patents if p['Source'] == src]
        src_status = Counter()
        for s in STATUS_VALUES:
            src_status[s] = sum(1 for p in src_patents if p.get('Status') == s)
        src_category = Counter()
        for c in CATEGORIES:
            src_category[c] = sum(1 for p in src_patents if p.get('Category') == c)
        per_source[src] = {
            'total': len(src_patents),
            'status': src_status,
            'category': src_category,
        }

    noa_patents = [
        p for p in patents
        if p.get('Action Items') == 'Notice of allowance issued'
    ]

    dated_patents = [p for p in patents if p.get('Deadlines') is not None]
    dated_patents.sort(key=lambda p: p['Deadlines'])

    return {
        'total': total,
        'status_counts': status_counts,
        'category_counts': category_counts,
        'per_source': per_source,
        'noa_patents': noa_patents,
        'upcoming_deadlines': dated_patents[:5],
    }


# ══════════════════════════════════════════════════════════════════════════════
# Local file output (openpyxl)
# ══════════════════════════════════════════════════════════════════════════════

def _write_patents_sheet(ws, all_patents):
    headers = ['Source'] + PATENT_COLUMNS
    col_widths = {
        'A': 16, 'B': 48, 'C': 31, 'D': 35, 'E': 31,
        'F': 19, 'G': 19, 'H': 17, 'I': 40, 'J': 35,
    }
    for col_letter, width in col_widths.items():
        ws.column_dimensions[col_letter].width = width

    for col_idx, header in enumerate(headers, 1):
        ws.cell(row=1, column=col_idx, value=header)

    for row_idx, patent in enumerate(all_patents, 2):
        ws.cell(row=row_idx, column=1, value=patent.get('Source', ''))
        for col_idx, col_name in enumerate(PATENT_COLUMNS, 2):
            val = patent.get(col_name)
            cell = ws.cell(row=row_idx, column=col_idx, value=val)
            if col_name in ('Deadlines', 'Published Date') and isinstance(val, datetime):
                cell.number_format = 'dd-mmm-yyyy'

    last_row = max(len(all_patents) + 1, 2)
    max_row = max(last_row, 200)

    dv_status = DataValidation(
        type='list', formula1='"' + ','.join(DROPDOWN_STATUS) + '"',
        allow_blank=True, showDropDown=False,
    )
    dv_status.error = 'Pick a value from the dropdown'
    dv_status.errorTitle = 'Invalid Status'
    dv_status.add(f'C2:C{max_row}')
    ws.add_data_validation(dv_status)

    dv_category = DataValidation(
        type='list', formula1='"' + ','.join(DROPDOWN_CATEGORY) + '"',
        allow_blank=True, showDropDown=False,
    )
    dv_category.error = 'Pick a value from the dropdown'
    dv_category.errorTitle = 'Invalid Category'
    dv_category.add(f'D2:D{max_row}')
    ws.add_data_validation(dv_category)

    dv_action = DataValidation(
        type='list', formula1='"' + ','.join(DROPDOWN_ACTION_ITEMS) + '"',
        allow_blank=True, showDropDown=False,
    )
    dv_action.error = 'Pick a value from the dropdown'
    dv_action.errorTitle = 'Invalid Action Item'
    dv_action.add(f'E2:E{max_row}')
    ws.add_data_validation(dv_action)

    table = Table(displayName="ConsolidatedData", ref=f"A1:J{last_row}")
    table.tableStyleInfo = TableStyleInfo(
        name="TableStyleMedium2",
        showFirstColumn=False, showLastColumn=False,
        showRowStripes=True, showColumnStripes=False,
    )
    ws.add_table(table)

    label_col = get_column_letter(len(headers) + 2)
    ws[f'{label_col}1'] = 'Patent Portfolio - Consolidated Data Entry'
    ws[f'{label_col}1'].font = Font(bold=True, size=14)


def _build_workbook(all_patents, source_labels):
    wb = openpyxl.Workbook()
    ws_patents = wb.active
    ws_patents.title = 'Patents'
    _write_patents_sheet(ws_patents, all_patents)
    ws_dashboard = wb.create_sheet('Dashboard')
    stats = compute_stats(all_patents, source_labels)
    build_dashboard(ws_dashboard, stats, source_labels)
    return wb


def generate_consolidated_local(config):
    """Local mode: read from disk, write to disk."""
    start = time.time()
    logger.info("Starting consolidation (local mode)...")

    all_patents = combine_sources_local(config)
    if not all_patents:
        logger.warning("No patent data found.")
        return False

    source_labels = [s['label'] for s in config['sources']]
    wb = _build_workbook(all_patents, source_labels)

    output_path = config['output_path']
    os.makedirs(os.path.dirname(output_path) or '.', exist_ok=True)

    for attempt in range(3):
        try:
            wb.save(output_path)
            break
        except PermissionError:
            if attempt < 2:
                logger.warning("Output file locked, retrying in 2s...")
                time.sleep(2)
            else:
                logger.error(f"Cannot write to {output_path}")
                wb.close()
                return False

    wb.close()
    elapsed = time.time() - start
    logger.info(f"Consolidated {len(all_patents)} patents -> {output_path} ({elapsed:.1f}s)")
    return True


# ══════════════════════════════════════════════════════════════════════════════
# OneDrive API output (no file download/upload -- reads and writes cell data)
# ══════════════════════════════════════════════════════════════════════════════

def _pct(count, total):
    return count / total if total > 0 else 0


def _write_patents_via_api(client, output_link, all_patents, session_id):
    """Write combined patent data to the Patents sheet via Excel API."""
    headers = ['Source'] + PATENT_COLUMNS
    rows = [headers]
    for p in all_patents:
        row = [p.get('Source', '')]
        for col in PATENT_COLUMNS:
            val = p.get(col)
            if val is None:
                val = ''
            elif isinstance(val, datetime):
                val = _datetime_to_serial(val)
            row.append(val)
        rows.append(row)

    n = len(rows)
    address = f'A1:J{n}'

    client.clear_sheet_range(output_link, 'Patents', 'A2:J1000', session_id)
    client.write_sheet_range(output_link, 'Patents', address, rows, session_id)

    if n > 1:
        date_fmt = 'dd-mmm-yyyy'
        fmt_rows = [[date_fmt, date_fmt]] * (n - 1)
        client.set_range_format(
            output_link, 'Patents', f'F2:G{n}', fmt_rows, session_id
        )

    logger.info(f"Wrote {n-1} patent rows to Patents sheet via API")


def _write_dashboard_via_api(client, output_link, stats, source_labels, session_id):
    """Write computed dashboard values to fixed cell positions via Excel API."""
    total = stats['total']
    sc = stats['status_counts']
    cc = stats['category_counts']
    per_source = stats['per_source']
    noa = stats['noa_patents'][:5]
    upcoming = stats['upcoming_deadlines'][:5]
    today_str = datetime.now().strftime('%d-%b-%Y')

    w = lambda sheet, addr, vals: client.write_sheet_range(
        output_link, sheet, addr, vals, session_id
    )

    # Subtitle date
    w('Dashboard', 'B3', [[f'Live Summary - Last updated: {today_str}']])

    # Summary big numbers (B7:G7)
    w('Dashboard', 'B7:G7', [[
        total,
        sc.get('Granted', 0),
        sc.get('PCT application filed', 0),
        sc.get('Non provisional submitted', 0),
        sc.get('Provisional submitted', 0),
        sc.get('National phase application', 0),
    ]])

    # Category breakdown counts + percentages (J7:K11)
    cat_rows = []
    for cat in CATEGORIES:
        cnt = cc.get(cat, 0)
        cat_rows.append([cnt, _pct(cnt, total)])
    w('Dashboard', 'J7:K11', cat_rows)

    # Status breakdown counts + percentages (C12:D16)
    status_rows = []
    for s in STATUS_VALUES:
        cnt = sc.get(s, 0)
        status_rows.append([cnt, _pct(cnt, total)])
    w('Dashboard', 'C12:D16', status_rows)

    # NOA big count (E12)
    w('Dashboard', 'E12', [[len(noa)]])

    # NOA patent details (E16:G20) -- clear first, then write
    noa_rows = []
    for i in range(5):
        if i < len(noa):
            p = noa[i]
            noa_rows.append([
                p.get('Title', ''),
                _datetime_to_serial(p.get('Deadlines')),
                p.get('Ref Number', ''),
            ])
        else:
            noa_rows.append(['', '', ''])
    w('Dashboard', f'E{ROW_NOA_DATA}:G{ROW_NOA_DATA + 4}', noa_rows)

    date_fmt = 'dd-mmm-yyyy'
    noa_date_fmt = [[date_fmt]] * 5
    client.set_range_format(
        output_link, 'Dashboard',
        f'F{ROW_NOA_DATA}:F{ROW_NOA_DATA + 4}', noa_date_fmt, session_id
    )

    # Upcoming deadlines (B24:D28)
    dl_rows = []
    for i in range(5):
        if i < len(upcoming):
            p = upcoming[i]
            dl_rows.append([
                p.get('Title', ''),
                _datetime_to_serial(p.get('Deadlines')),
                p.get('Status', ''),
            ])
        else:
            dl_rows.append(['', '', ''])
    w('Dashboard', f'B{ROW_DEADLINES_DATA}:D{ROW_DEADLINES_DATA + 4}', dl_rows)

    dl_date_fmt = [[date_fmt]] * 5
    client.set_range_format(
        output_link, 'Dashboard',
        f'C{ROW_DEADLINES_DATA}:C{ROW_DEADLINES_DATA + 4}', dl_date_fmt, session_id
    )

    # Per-Source Summary data (C33:H35)
    ps_rows = []
    for src in source_labels:
        ps = per_source.get(src, {})
        ps_s = ps.get('status', {})
        ps_rows.append([
            ps.get('total', 0),
            ps_s.get('Granted', 0),
            ps_s.get('PCT application filed', 0),
            ps_s.get('Non provisional submitted', 0),
            ps_s.get('Provisional submitted', 0),
            ps_s.get('National phase application', 0),
        ])
    n_src = len(source_labels)
    w('Dashboard', f'C{ROW_PER_SOURCE_DATA}:H{ROW_PER_SOURCE_DATA + n_src - 1}', ps_rows)

    # Per-Source Category data (C40:G42)
    pc_rows = []
    for src in source_labels:
        ps = per_source.get(src, {})
        ps_c = ps.get('category', {})
        pc_rows.append([ps_c.get(cat, 0) for cat in CATEGORIES])
    w('Dashboard', f'C{ROW_PER_CAT_DATA}:G{ROW_PER_CAT_DATA + n_src - 1}', pc_rows)

    logger.info("Wrote dashboard values via API")


def _build_expected_patent_rows(all_patents):
    """Build the 2D array we would write to the Patents sheet."""
    headers = ['Source'] + PATENT_COLUMNS
    rows = [headers]
    for p in all_patents:
        row = [p.get('Source', '')]
        for col in PATENT_COLUMNS:
            val = p.get(col)
            if val is None:
                val = ''
            elif isinstance(val, datetime):
                val = _datetime_to_serial(val)
            row.append(val)
        rows.append(row)
    return rows


def _normalize_cell(val):
    """Normalize a cell value for comparison (None, '', 0-types all handled)."""
    if val is None:
        return ''
    if isinstance(val, float) and val == int(val):
        return int(val)
    return val


def _rows_match(expected, existing):
    """Compare two 2D arrays, only checking columns present in expected rows."""
    if len(expected) != len(existing):
        return False
    for exp_row, cur_row in zip(expected, existing):
        num_cols = len(exp_row)
        for c_idx in range(num_cols):
            exp_val = _normalize_cell(exp_row[c_idx])
            cur_val = _normalize_cell(cur_row[c_idx] if c_idx < len(cur_row) else '')
            if exp_val != cur_val:
                return False
    return True


# ══════════════════════════════════════════════════════════════════════════════
# Reverse sync (output -> sources)
# ══════════════════════════════════════════════════════════════════════════════

# Column indices in the OUTPUT sheet (A=0 .. J=9)
_OUT_COL_SOURCE = 0
_OUT_COL_REF = 7

# Column index of Ref Number in SOURCE sheets (A=0 .. I=8)
_SRC_COL_REF = 6


def reverse_sync_onedrive(env_config, client, last_synced_snapshot):
    """Push edits made in the output file back to the correct source files.

    Compares the current output Patents sheet with *last_synced_snapshot*
    (a 2D array captured after the last forward sync).  Any row that
    differs is written back to the source identified by its Source column.

    Returns the number of rows written back.
    """
    if not last_synced_snapshot or len(last_synced_snapshot) < 2:
        return 0

    output_link = env_config['output_link']
    current_output = client.read_sheet_data(output_link, 'Patents')
    if not current_output or len(current_output) < 2:
        return 0

    num_compare = min(len(last_synced_snapshot), len(current_output))
    changes_by_source = {}

    for r in range(1, num_compare):
        snap_row = last_synced_snapshot[r]
        curr_row = current_output[r]

        row_changed = False
        for c in range(min(len(snap_row), 10)):
            if _normalize_cell(snap_row[c]) != _normalize_cell(
                curr_row[c] if c < len(curr_row) else ''
            ):
                row_changed = True
                break

        if not row_changed:
            continue

        source_label = str(curr_row[_OUT_COL_SOURCE]) if curr_row else ''
        if not source_label:
            continue

        old_ref = _normalize_cell(
            snap_row[_OUT_COL_REF] if len(snap_row) > _OUT_COL_REF else ''
        )
        new_source_data = [
            curr_row[c] if c < len(curr_row) else ''
            for c in range(1, 10)
        ]

        changes_by_source.setdefault(source_label, []).append(
            (old_ref, new_source_data)
        )

    if not changes_by_source:
        return 0

    label_to_link = {s['label']: s['link'] for s in env_config['sources']}
    total_changes = 0

    for label, changes in changes_by_source.items():
        link = label_to_link.get(label)
        if not link:
            logger.warning(f"Reverse sync: unknown source '{label}', skipping")
            continue

        source_rows = client.read_sheet_data(link, 'Patents')
        if not source_rows or len(source_rows) < 2:
            logger.warning(f"Reverse sync: empty source '{label}', skipping")
            continue

        ref_to_row = {}
        title_to_row = {}
        for idx in range(1, len(source_rows)):
            row = source_rows[idx]
            ref = _normalize_cell(row[_SRC_COL_REF] if len(row) > _SRC_COL_REF else '')
            title = _normalize_cell(row[0] if row else '')
            if ref:
                ref_to_row[ref] = idx
            if title:
                title_to_row.setdefault(title, idx)

        session_id = client.create_session(link, persistent=True)
        try:
            for old_ref, new_data in changes:
                row_idx = ref_to_row.get(old_ref)

                if row_idx is None:
                    new_title = _normalize_cell(new_data[0]) if new_data else ''
                    row_idx = title_to_row.get(new_title)

                if row_idx is None:
                    logger.warning(
                        f"Reverse sync: cannot find Ref={old_ref} in {label}"
                    )
                    continue

                excel_row = row_idx + 1
                client.write_sheet_range(
                    link, 'Patents', f'A{excel_row}:I{excel_row}',
                    [new_data], session_id,
                )
                client.set_range_format(
                    link, 'Patents',
                    f'E{excel_row}:F{excel_row}',
                    [['dd-mmm-yyyy', 'dd-mmm-yyyy']], session_id,
                )
                total_changes += 1
                logger.info(
                    f"Reverse sync: wrote Ref={old_ref} back to {label} "
                    f"(row {excel_row})"
                )
        finally:
            client.close_session(link, session_id)

    logger.info(f"Reverse sync complete: {total_changes} row(s) updated")
    return total_changes


# ══════════════════════════════════════════════════════════════════════════════
# Forward sync (sources -> output)
# ══════════════════════════════════════════════════════════════════════════════

def generate_consolidated_onedrive(env_config, client):
    """OneDrive mode: read sources, compare with output, write only if different.

    Returns (success: bool, snapshot: list | None).
    *snapshot* is the 2D array written to the output Patents sheet,
    used by reverse_sync_onedrive on the next cycle to detect edits.
    """
    start = time.time()
    logger.info("Starting consolidation (OneDrive API mode)...")

    all_patents = combine_sources_onedrive(env_config, client)
    if not all_patents:
        logger.warning("No patent data found in any OneDrive source.")
        return False, None

    source_labels = [s['label'] for s in env_config['sources']]
    output_link = env_config['output_link']

    expected_rows = _build_expected_patent_rows(all_patents)

    try:
        existing_rows = client.read_sheet_data(output_link, 'Patents')
        logger.info(f"Read {len(existing_rows)} rows from output Patents sheet")
    except Exception as e:
        logger.warning(f"Could not read output file for comparison: {e}")
        existing_rows = None

    if existing_rows is not None and _rows_match(expected_rows, existing_rows):
        elapsed = time.time() - start
        logger.info(
            f"Output already up-to-date ({len(all_patents)} patents, "
            f"no write needed) ({elapsed:.1f}s)"
        )
        return True, expected_rows

    if existing_rows is not None:
        logger.info(
            f"Data differs (source: {len(expected_rows)} rows, "
            f"output: {len(existing_rows)} rows) -- updating output..."
        )
    else:
        logger.info("Writing to output for the first time...")

    stats = compute_stats(all_patents, source_labels)

    session_id = client.create_session(output_link, persistent=True)
    try:
        _write_patents_via_api(client, output_link, all_patents, session_id)
        _write_dashboard_via_api(client, output_link, stats, source_labels, session_id)
    finally:
        client.close_session(output_link, session_id)

    elapsed = time.time() - start
    logger.info(f"Consolidated {len(all_patents)} patents via API ({elapsed:.1f}s)")
    return True, expected_rows


# Backward-compatible alias
def generate_consolidated(config):
    return generate_consolidated_local(config)


if __name__ == '__main__':
    logging.basicConfig(
        level=logging.INFO,
        format='%(asctime)s [%(levelname)s] %(message)s',
    )

    env_cfg = load_env_config()
    if env_cfg:
        from onedrive_client import OneDriveClient
        od = OneDriveClient(**env_cfg['azure'])
        ok, _snapshot = generate_consolidated_onedrive(env_cfg, od)
    else:
        logger.info("No .env OneDrive config found, using local config.json")
        cfg = load_config()
        generate_consolidated_local(cfg)
