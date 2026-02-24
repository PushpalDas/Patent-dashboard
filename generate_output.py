"""Generate a fresh, fully-formatted consolidated Excel file locally.

Reads patent data from the 3 OneDrive source files configured in .env,
builds a workbook with a Patents sheet + Dashboard, and saves it locally.
Upload the resulting file to OneDrive and set its link as EXCEL_OUTPUT.
"""

import logging
import os

logging.basicConfig(
    level=logging.INFO,
    format='%(asctime)s [%(levelname)s] %(message)s',
)

from dotenv import load_dotenv
load_dotenv()

from sync_engine import combine_sources_onedrive, _build_workbook
from onedrive_client import OneDriveClient


def _load_sources_config():
    """Load just Azure creds + source links (EXCEL_OUTPUT not required)."""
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

    if not sources:
        return None
    return {
        'azure': {
            'client_id': client_id,
            'tenant_id': tenant_id,
            'client_secret': client_secret,
        },
        'sources': sources,
    }


def main():
    env = _load_sources_config()
    if not env:
        print("ERROR: .env missing Azure credentials or EXCEL_SOURCE links")
        return

    client = OneDriveClient(**env['azure'])

    print("Reading patents from OneDrive sources...")
    all_patents = combine_sources_onedrive(env, client)
    if not all_patents:
        print("ERROR: No patent data found in any source file.")
        return

    print(f"Found {len(all_patents)} patents total.")
    source_labels = [s['label'] for s in env['sources']]
    wb = _build_workbook(all_patents, source_labels)

    out_path = os.path.join('temp', 'Consolidated Dashboard.xlsx')
    os.makedirs('temp', exist_ok=True)
    wb.save(out_path)
    wb.close()

    print(f"\nSaved to: {out_path}")
    print("Next steps:")
    print("  1. Upload this file to OneDrive")
    print("  2. Copy its sharing link")
    print("  3. Set EXCEL_OUTPUT=<link> in your .env file")
    print("  4. Run: python main.py")


if __name__ == '__main__':
    main()
