"""
OneDrive client using Microsoft Graph Excel API.

Reads and writes Excel cell data directly via the API -- no file
downloads or uploads needed. Works even when files are open.
"""

import base64
import logging
import time

import msal
import requests

logger = logging.getLogger(__name__)

RETRYABLE_CODES = (423, 429, 503, 504)


class OneDriveClient:
    GRAPH_BASE = 'https://graph.microsoft.com/v1.0'
    SCOPES = ['https://graph.microsoft.com/.default']

    def __init__(self, client_id, tenant_id, client_secret):
        self._app = msal.ConfidentialClientApplication(
            client_id,
            authority=f'https://login.microsoftonline.com/{tenant_id}',
            client_credential=client_secret,
        )
        self._token = None
        self._token_expiry = 0
        self._item_cache = {}

    # ── Auth ──────────────────────────────────────────────────────────────

    def _get_token(self):
        now = time.time()
        if self._token and now < self._token_expiry - 60:
            return self._token

        result = self._app.acquire_token_for_client(scopes=self.SCOPES)
        if 'access_token' not in result:
            error = result.get('error_description', result.get('error', 'Unknown'))
            raise RuntimeError(f"Azure AD authentication failed: {error}")

        self._token = result['access_token']
        self._token_expiry = now + result.get('expires_in', 3600)
        logger.info("Acquired new access token")
        return self._token

    def _headers(self, session_id=None):
        h = {
            'Authorization': f'Bearer {self._get_token()}',
            'Content-Type': 'application/json',
        }
        if session_id:
            h['workbook-session-id'] = session_id
        return h

    # ── Sharing link resolution ───────────────────────────────────────────

    @staticmethod
    def _encode_sharing_url(url):
        encoded = base64.urlsafe_b64encode(url.encode('utf-8')).decode('ascii')
        return 'u!' + encoded.rstrip('=')

    def _get_item_ids(self, sharing_url):
        """Resolve sharing URL to (driveId, itemId). Cached per URL."""
        if sharing_url in self._item_cache:
            return self._item_cache[sharing_url]

        encoded = self._encode_sharing_url(sharing_url)
        resp = requests.get(
            f'{self.GRAPH_BASE}/shares/{encoded}/driveItem',
            headers=self._headers(),
        )
        resp.raise_for_status()
        item = resp.json()
        ids = (item['parentReference']['driveId'], item['id'])
        self._item_cache[sharing_url] = ids
        return ids

    def _workbook_url(self, sharing_url):
        """Build the base workbook URL for Excel API calls."""
        drive_id, item_id = self._get_item_ids(sharing_url)
        return f'{self.GRAPH_BASE}/drives/{drive_id}/items/{item_id}/workbook'

    # ── Retry wrapper ─────────────────────────────────────────────────────

    def _request_with_retry(self, method, url, max_retries=3, **kwargs):
        for attempt in range(max_retries):
            resp = requests.request(method, url, **kwargs)
            if resp.status_code in RETRYABLE_CODES and attempt < max_retries - 1:
                wait = 2 ** (attempt + 1)
                logger.warning(f"HTTP {resp.status_code}, retrying in {wait}s...")
                time.sleep(wait)
                continue
            resp.raise_for_status()
            return resp
        return resp

    # ── Workbook sessions (avoids locking) ────────────────────────────────

    def create_session(self, sharing_url, persistent=False):
        """Create a workbook session. Non-persistent sessions don't lock the file."""
        wb_url = self._workbook_url(sharing_url)
        resp = self._request_with_retry(
            'POST', f'{wb_url}/createSession',
            headers=self._headers(),
            json={'persistChanges': persistent},
        )
        session_id = resp.json().get('id')
        logger.info(f"Created workbook session (persistent={persistent})")
        return session_id

    def close_session(self, sharing_url, session_id):
        """Close a workbook session."""
        wb_url = self._workbook_url(sharing_url)
        try:
            requests.post(
                f'{wb_url}/closeSession',
                headers=self._headers(session_id),
            )
            logger.info("Closed workbook session")
        except Exception:
            pass

    # ── Read data ─────────────────────────────────────────────────────────

    def read_sheet_data(self, sharing_url, sheet_name='Patents'):
        """Read all used data from a worksheet. Returns list of rows (each row is a list)."""
        wb_url = self._workbook_url(sharing_url)
        resp = self._request_with_retry(
            'GET',
            f'{wb_url}/worksheets/{sheet_name}/usedRange',
            headers=self._headers(),
        )
        data = resp.json()
        values = data.get('values', [])
        logger.info(f"Read {len(values)} rows from {sheet_name}")
        return values

    # ── Write data ────────────────────────────────────────────────────────

    def write_sheet_range(self, sharing_url, sheet_name, address, values,
                          session_id=None):
        """Write a 2D array of values to a specific range in a worksheet."""
        wb_url = self._workbook_url(sharing_url)
        resp = self._request_with_retry(
            'PATCH',
            f'{wb_url}/worksheets/{sheet_name}/range(address=\'{address}\')',
            headers=self._headers(session_id),
            json={'values': values},
        )
        logger.info(f"Wrote {len(values)} rows to {sheet_name}!{address}")
        return resp.json()

    def set_range_format(self, sharing_url, sheet_name, address,
                         number_format, session_id=None):
        """Set the number format on a range (e.g. 'dd-mmm-yyyy' for dates)."""
        wb_url = self._workbook_url(sharing_url)
        rows = number_format if isinstance(number_format, list) else None
        if rows is None:
            resp = self._request_with_retry(
                'GET',
                f'{wb_url}/worksheets/{sheet_name}/range(address=\'{address}\')',
                headers=self._headers(session_id),
            )
            row_count = resp.json().get('rowCount', 1)
            col_count = resp.json().get('columnCount', 1)
            rows = [[number_format] * col_count for _ in range(row_count)]
        self._request_with_retry(
            'PATCH',
            f'{wb_url}/worksheets/{sheet_name}/range(address=\'{address}\')',
            headers=self._headers(session_id),
            json={'numberFormat': rows},
        )
        logger.info(f"Set format on {sheet_name}!{address}")

    def clear_sheet_range(self, sharing_url, sheet_name, address,
                          session_id=None):
        """Clear cell contents in a range (keeps formatting)."""
        wb_url = self._workbook_url(sharing_url)
        resp = self._request_with_retry(
            'POST',
            f'{wb_url}/worksheets/{sheet_name}/range(address=\'{address}\')/clear',
            headers=self._headers(session_id),
            json={'applyTo': 'Contents'},
        )
        logger.info(f"Cleared {sheet_name}!{address}")
        return resp

    # ── File metadata ─────────────────────────────────────────────────────

    def get_last_modified(self, sharing_url):
        """Get the lastModifiedDateTime of a file."""
        encoded = self._encode_sharing_url(sharing_url)
        resp = requests.get(
            f'{self.GRAPH_BASE}/shares/{encoded}/driveItem',
            headers=self._headers(),
            params={'$select': 'lastModifiedDateTime'},
        )
        resp.raise_for_status()
        return resp.json().get('lastModifiedDateTime')
