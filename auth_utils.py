import os
import threading
from google.oauth2 import service_account
from googleapiclient.discovery import build
import gspread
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

    if use_cache:
        with _AUTH_LOCK:
            _cached_drive_service = drive_service
            _cached_gc = gc
    return drive_service, gc, creds