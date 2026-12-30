import os
import random
import threading
import time
from collections import deque
from google.oauth2 import service_account
from googleapiclient.discovery import build
import gspread
from gspread.exceptions import APIError
from requests.adapters import HTTPAdapter
from urllib3.util.retry import Retry

SCOPES = [
    'https://www.googleapis.com/auth/drive',
    'https://www.googleapis.com/auth/spreadsheets',
]

_AUTH_LOCK = threading.Lock()
_cached_creds = None
_cached_drive_service = None
_cached_gc = None

_SHEETS_RATE_LOCK = threading.Lock()
_SHEETS_READ_TIMESTAMPS = deque()


def reset_services_cache():
    """Clears cached credentials and API clients (call at the start of each request)."""
    global _cached_creds, _cached_drive_service, _cached_gc
    with _AUTH_LOCK:
        _cached_creds = None
        _cached_drive_service = None
        _cached_gc = None


def get_credentials(use_cache=True):
    """Loads (and optionally caches) Google credentials."""
    global _cached_creds
    with _AUTH_LOCK:
        if use_cache and _cached_creds is not None:
            return _cached_creds

        BASE_DIR = os.path.dirname(os.path.abspath(__file__))
        SERVICE_ACCOUNT_FILENAME = os.getenv('SERVICE_ACCOUNT_FILENAME', 'ct-kpi-automation-d56fab25ab61.json')
        SERVICE_ACCOUNT_FILE = os.path.join(BASE_DIR, SERVICE_ACCOUNT_FILENAME)

        if not os.path.exists(SERVICE_ACCOUNT_FILE):
            # Fallback to default credentials if running in GCP environment without a key file
            try:
                import google.auth
                creds, _ = google.auth.default(scopes=SCOPES)
                # Log identity so you can verify it has Drive access
                print(f"Running in Cloud: Using service identity {getattr(creds, 'service_account_email', 'Default Service Account')}")
            except Exception:
                raise FileNotFoundError(f"Service account file not found at {SERVICE_ACCOUNT_FILE}")
        else:
            creds = service_account.Credentials.from_service_account_file(SERVICE_ACCOUNT_FILE, scopes=SCOPES)
            print(f"Running Locally: Using service account {creds.service_account_email}")

        if use_cache:
            _cached_creds = creds
        return creds


def build_drive_service(creds=None):
    """Builds a fresh Drive v3 client (safe for worker threads) using cached credentials."""
    if creds is None:
        creds = get_credentials(use_cache=True)
    return build('drive', 'v3', credentials=creds, cache_discovery=False)


class _ConnectionRetry(Retry):
    """Retries idempotent methods on 5xx/connection drops, and POST only on connection drops."""

    def is_retry(self, method, status_code, has_retry_after=False):
        if method.upper() == "POST":
            return False
        return super().is_retry(method, status_code, has_retry_after)


def _configure_session_retries(session, total=4, backoff_factor=0.5):
    """Mounts a retry adapter so stale keep-alive drops (RemoteDisconnected) auto-retry."""
    if session is None:
        return
    retry = _ConnectionRetry(
        total=total,
        connect=total,
        read=total,
        status=total,
        backoff_factor=backoff_factor,
        status_forcelist=(500, 502, 503, 504),
        allowed_methods=frozenset({"HEAD", "GET", "PUT", "DELETE", "OPTIONS", "TRACE", "POST"}),
        raise_on_status=False,
    )
    adapter = HTTPAdapter(max_retries=retry)
    session.mount("https://", adapter)
    session.mount("http://", adapter)


def _wait_for_read_slot(max_reads_per_min, window_s=60.0):
    """Enforces a process-wide sliding-window cap on Sheets API read requests."""
    while True:
        with _SHEETS_RATE_LOCK:
            now = time.monotonic()
            while _SHEETS_READ_TIMESTAMPS and now - _SHEETS_READ_TIMESTAMPS[0] >= window_s:
                _SHEETS_READ_TIMESTAMPS.popleft()
            if len(_SHEETS_READ_TIMESTAMPS) < max_reads_per_min:
                _SHEETS_READ_TIMESTAMPS.append(now)
                return
            wait_s = window_s - (now - _SHEETS_READ_TIMESTAMPS[0]) + 0.25
        if wait_s > 0:
            time.sleep(wait_s)


def _install_gspread_guard(gc, max_reads_per_min=45, max_retries=5, base_delay=2.0):
    """Wraps gspread's HTTPClient.request with read throttling and 429/5xx retry backoff."""
    http_client = getattr(gc, "http_client", None)
    if http_client is None or getattr(http_client, "_kpi_guard_installed", False):
        return

    orig_request = http_client.request

    def guarded_request(method, endpoint, params=None, data=None, json=None, files=None, headers=None):
        method_upper = method.upper()
        is_read = (method_upper == "GET") or ("batchGet" in str(endpoint))

        for attempt in range(max_retries):
            if is_read:
                _wait_for_read_slot(max_reads_per_min)

            try:
                return orig_request(
                    method,
                    endpoint,
                    params=params,
                    data=data,
                    json=json,
                    files=files,
                    headers=headers,
                )
            except APIError as e:
                resp = getattr(e, "response", None)
                status = getattr(resp, "status_code", None)
                # Always retry 429 (rejected before execution); only retry 5xx on non-POST methods.
                retryable = (status == 429) or (status in (500, 502, 503, 504) and method_upper != "POST")
                if not retryable or attempt == max_retries - 1:
                    raise

                resp_headers = getattr(resp, "headers", None) or {}
                retry_after = resp_headers.get("Retry-After")
                if retry_after and str(retry_after).strip().isdigit():
                    sleep_s = float(retry_after) + 0.5
                else:
                    sleep_s = min(65.0, base_delay * (2 ** attempt)) + random.uniform(0.3, 1.0)

                print(f"   ⚠️ Sheets API {status} on {method_upper}; retrying in {sleep_s:.1f}s (attempt {attempt + 1}/{max_retries})...")
                time.sleep(sleep_s)

    http_client.request = guarded_request
    http_client._kpi_guard_installed = True


def get_services(use_cache=True):
    """Initializes and returns (cached per request) Google Drive and GSpread clients."""
    global _cached_drive_service, _cached_gc
    if use_cache:
        with _AUTH_LOCK:
            if _cached_drive_service is not None and _cached_gc is not None and _cached_creds is not None:
                return _cached_drive_service, _cached_gc, _cached_creds

    creds = get_credentials(use_cache=use_cache)
    drive_service = build('drive', 'v3', credentials=creds, cache_discovery=False)
    gc = gspread.authorize(creds)
    _configure_session_retries(getattr(gc.http_client, 'session', None))
    _configure_session_retries(getattr(getattr(gc.http_client, 'session', None), '_auth_request_session', None))
    _install_gspread_guard(gc)

    if use_cache:
        with _AUTH_LOCK:
            _cached_drive_service = drive_service
            _cached_gc = gc
    return drive_service, gc, creds