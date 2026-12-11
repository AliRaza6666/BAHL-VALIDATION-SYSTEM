"""Active ATL list: Vercel Blob storage, the snapshot loader, and the build/activate step.

No database. The FBR ATL workbook is turned into a small snapshot (atl_snapshot.build) and kept
in Vercel Blob (public store; the ATL is public FBR data):

  atl/uploads/<name>-<random>.xlsx   raw workbook sent by the browser, deleted after the build
  atl/snapshot-<hash16>.npz          snapshot, named by its SHA-256 and never changed
  atl/snapshot-<hash16>.json         its metadata (used by scripts/atl/upload_snapshot.mjs --rollback)
  atl/latest.json                    pointer to the active snapshot plus its metadata

Environment:
  BLOB_READ_WRITE_TOKEN  set by Vercel when a Blob store is connected to the project
  ATL_LATEST_URL         optional: URL of atl/latest.json (default: derived from the token)
  ATL_SNAPSHOT_PATH      optional: local .npz file, for local development and tests (no Blob)
  ATL_MIN_ROWS           optional: integrity minimum for the build, default 8,000,000

The Blob REST calls below mirror what @vercel/blob 2.9.0 sends (see its dist/chunk-*.js).
"""
import hashlib
import json
import os
import re
import shutil
import tempfile
import threading
import time
import urllib.error
import urllib.parse
import urllib.request
from datetime import datetime, timedelta, timezone

try:
    from backend.atl_snapshot import Snapshot, build
except ModuleNotFoundError:
    from atl_snapshot import Snapshot, build

BLOB_API_VERSION = '13'
LATEST_PATHNAME = 'atl/latest.json'
UPLOAD_PREFIX = 'atl/uploads/'
SNAPSHOT_RE = re.compile(r'atl/snapshot-([0-9a-f]{16})\.(npz|json)')
KEEP_SNAPSHOTS = 2
STALE_UPLOAD_SECONDS = 24 * 3600
RECHECK_SECONDS = 60
DEFAULT_MIN_ROWS = 8_000_000
MAX_WORKBOOK_BYTES = 400 * 1024 * 1024  # /tmp on Vercel is 500 MB
PKT = timezone(timedelta(hours=5), 'PKT')  # Asia/Karachi, no daylight saving


class BlobError(RuntimeError):
    pass


class AtlBuildError(Exception):
    def __init__(self, message: str, status: int = 400):
        super().__init__(message)
        self.message = message
        self.status = status


# ---------------------------------------------------------------- Vercel Blob (REST)

def blob_token() -> str:
    return os.environ.get('BLOB_READ_WRITE_TOKEN', '').strip()


def store_id(token: str = None) -> str:
    """'vercel_blob_rw_<storeId>_<secret>' -> '<storeId>' (same split as @vercel/blob)."""
    parts = (blob_token() if token is None else token).split('_')
    return parts[3] if len(parts) > 4 and parts[:3] == ['vercel', 'blob', 'rw'] else ''


def public_base_url(token: str = None) -> str:
    sid = store_id(token)
    return f'https://{sid}.public.blob.vercel-storage.com' if sid else ''


def _api_url() -> str:
    return (os.environ.get('VERCEL_BLOB_API_URL') or 'https://vercel.com/api/blob').rstrip('/')


def _api(method: str, path_and_query: str, body: bytes = None, headers: dict = None, timeout: int = 120):
    token = blob_token()
    if not token:
        raise BlobError('BLOB_READ_WRITE_TOKEN is not set')
    last_error = None
    for attempt in range(3):
        req = urllib.request.Request(_api_url() + path_and_query, data=body, method=method)
        req.add_header('authorization', f'Bearer {token}')
        req.add_header('x-api-version', BLOB_API_VERSION)
        req.add_header('x-api-blob-request-attempt', str(attempt))
        if store_id(token):
            req.add_header('x-vercel-blob-store-id', store_id(token))
        for key, value in (headers or {}).items():
            req.add_header(key, value)
        try:
            with urllib.request.urlopen(req, timeout=timeout) as resp:
                raw = resp.read()
                return json.loads(raw) if raw else None
        except urllib.error.HTTPError as exc:
            detail = ''
            try:
                detail = (json.loads(exc.read()).get('error') or {}).get('message') or ''
            except Exception:
                pass
            last_error = BlobError(f'Vercel Blob {method} failed: HTTP {exc.code} {detail}'.strip())
            if exc.code < 500:
                raise last_error from exc
        except urllib.error.URLError as exc:
            last_error = BlobError(f'Vercel Blob {method} failed: {exc.reason}')
        time.sleep(1 + attempt)
    raise last_error


def put(pathname: str, data: bytes, *, content_type: str, allow_overwrite: bool = False,
        cache_max_age: int = None) -> dict:
    headers = {
        'x-vercel-blob-access': 'public',
        'x-content-type': content_type,
        'x-add-random-suffix': '0',
        'x-allow-overwrite': '1' if allow_overwrite else '0',
    }
    if cache_max_age is not None:
        headers['x-cache-control-max-age'] = str(cache_max_age)
    query = urllib.parse.urlencode({'pathname': pathname})
    return _api('PUT', f'/?{query}', data, headers, timeout=300)


def delete(urls) -> None:
    urls = [u for u in urls if u]
    if urls:
        _api('POST', '/delete', json.dumps({'urls': urls}).encode('utf-8'),
             {'content-type': 'application/json'})


def list_blobs(prefix: str) -> list:
    blobs, cursor = [], None
    while True:
        params = {'prefix': prefix, 'limit': '1000'}
        if cursor:
            params['cursor'] = cursor
        res = _api('GET', '/?' + urllib.parse.urlencode(params)) or {}
        blobs.extend(res.get('blobs') or [])
        cursor = res.get('cursor')
        if not res.get('hasMore') or not cursor:
            return blobs


# ---------------------------------------------------------------- list info

def to_pkt(utc_text) -> str:
    """'2026-12-11T09:05:00Z' -> '2026-12-11 14:05 PKT'. Unknown formats are returned unchanged."""
    if not utc_text:
        return ''
    try:
        dt = datetime.fromisoformat(str(utc_text).replace('Z', '+00:00'))
    except ValueError:
        return str(utc_text)
    if dt.tzinfo is None:
        dt = dt.replace(tzinfo=timezone.utc)
    return dt.astimezone(PKT).strftime('%Y-%m-%d %H:%M PKT')


def _utc_now_text() -> str:
    return datetime.now(timezone.utc).strftime('%Y-%m-%dT%H:%M:%SZ')


def list_info(meta: dict) -> dict:
    """What the UI and the ATL reports show about the active list."""
    uploaded = meta.get('uploaded_at_utc') or meta.get('built_at_utc') or ''
    return {
        'source_file': meta.get('source_file') or '',
        'uploaded_at_utc': uploaded,
        'uploaded_at_pkt': to_pkt(uploaded),
        'total_records': meta.get('total_records'),
        'unique_cnic': meta.get('unique_cnic'),
        'unique_ntn': meta.get('unique_ntn'),
        'fbr_updated_on': meta.get('fbr_updated_on') or None,
        'snapshot_sha256': meta.get('snapshot_sha256') or '',
    }


# ---------------------------------------------------------------- loader

_state = {'key': None, 'snap': None, 'info': None, 'sha': None, 'checked': 0.0, 'none': False,
          'error': None}
_lock = threading.Lock()


def reset_cache() -> None:
    with _lock:
        _state.update(key=None, snap=None, info=None, sha=None, checked=0.0, none=False, error=None)


def latest_url() -> str:
    override = os.environ.get('ATL_LATEST_URL', '').strip()
    if override:
        return override
    base = public_base_url()
    return f'{base}/{LATEST_PATHNAME}' if base else ''


def is_configured() -> bool:
    return bool(os.environ.get('ATL_SNAPSHOT_PATH', '').strip() or latest_url())


def _fetch(url: str, timeout: int = 60) -> bytes:
    with urllib.request.urlopen(url, timeout=timeout) as resp:
        return resp.read()


def _snapshot_bytes(sha: str, url: str) -> bytes:
    """Download a snapshot once per instance (cached in /tmp by hash) and verify its hash."""
    cache = os.path.join(tempfile.gettempdir(), f'atl-{sha[:16]}.npz')
    if os.path.exists(cache):
        with open(cache, 'rb') as fh:
            data = fh.read()
        if hashlib.sha256(data).hexdigest() == sha:
            return data
    data = _fetch(url)
    if hashlib.sha256(data).hexdigest() != sha:
        raise RuntimeError('downloaded ATL snapshot does not match its SHA-256')
    with open(cache, 'wb') as fh:
        fh.write(data)
    return data


def get_snapshot():
    """Return (Snapshot, info) for the active ATL list, or (None, None) if none is uploaded.

    Loaded once per instance; latest.json is re-checked every RECHECK_SECONDS. If a refresh fails,
    the snapshot already in memory keeps being used. Raises RuntimeError only when a list exists
    but no snapshot could be loaded.
    """
    local = os.environ.get('ATL_SNAPSHOT_PATH', '').strip()
    with _lock:
        if local:
            if _state['key'] != ('local', local):
                with open(local, 'rb') as fh:
                    snap = Snapshot(fh.read())
                _state.update(key=('local', local), snap=snap, info=list_info(snap.meta),
                              sha=snap.meta.get('source_sha256'), none=False, error=None)
            return _state['snap'], _state['info']

        url = latest_url()
        if not url:
            return None, None
        key = ('blob', url)
        if _state['key'] != key:
            _state.update(key=key, snap=None, info=None, sha=None, checked=0.0, none=False, error=None)
        now = time.time()
        if now - _state['checked'] < RECHECK_SECONDS and (_state['snap'] is not None or _state['none']):
            return _state['snap'], _state['info']
        try:
            try:
                latest = json.loads(_fetch(url, timeout=15))
            except urllib.error.HTTPError as exc:
                if exc.code != 404:
                    raise
                _state.update(snap=None, info=None, sha=None, none=True, checked=now, error=None)
                return None, None
            sha = latest['snapshot_sha256']
            if sha != _state['sha']:
                snap = Snapshot(_snapshot_bytes(sha, latest['snapshot_url']))
                _state.update(snap=snap, sha=sha)
            _state.update(info=list_info(latest), none=False, checked=now, error=None)
        except Exception as exc:
            _state['error'] = str(exc)
            _state['checked'] = now
            if _state['snap'] is None:
                raise RuntimeError(f'ATL list could not be loaded: {exc}') from exc
        return _state['snap'], _state['info']


def status() -> dict:
    if not is_configured():
        return {'configured': False, 'active': False, 'list': None, 'error': None}
    try:
        snap, info = get_snapshot()
    except Exception as exc:
        return {'configured': True, 'active': False, 'list': None, 'error': str(exc)}
    return {'configured': True, 'active': snap is not None, 'list': info, 'error': _state['error']}


# ---------------------------------------------------------------- build and activate

def is_upload_url(url: str) -> bool:
    """Only workbooks uploaded to atl/uploads/ in this project's own Blob store are accepted."""
    base = public_base_url()
    if not base or not isinstance(url, str):
        return False
    try:
        parts = urllib.parse.urlsplit(url)
        expected_host = urllib.parse.urlsplit(base).hostname
    except ValueError:
        return False
    path = urllib.parse.unquote(parts.path)
    return (parts.scheme == 'https' and parts.hostname == expected_host and not parts.query
            and path.startswith('/' + UPLOAD_PREFIX) and path.lower().endswith('.xlsx')
            and '..' not in path and '/' not in path[len('/' + UPLOAD_PREFIX):])


def _safe_xlsx_name(name: str) -> str:
    base = os.path.basename(str(name or '').replace('\\', '/')) or 'ATL.xlsx'
    base = re.sub(r'[^A-Za-z0-9._ ()-]+', '_', base).strip() or 'ATL.xlsx'
    return base if base.lower().endswith('.xlsx') else base + '.xlsx'


def _download(url: str, path: str) -> None:
    total = 0
    with urllib.request.urlopen(url, timeout=120) as resp, open(path, 'wb') as out:
        while True:
            chunk = resp.read(1 << 20)
            if not chunk:
                break
            total += len(chunk)
            if total > MAX_WORKBOOK_BYTES:
                raise AtlBuildError('The ATL workbook is larger than 400 MB.', 413)
            out.write(chunk)


def snapshots_to_delete(blobs: list, active_key: str, keep: int = KEEP_SNAPSHOTS) -> list:
    """URLs of snapshot files to remove: keep the active snapshot plus the newest others, `keep` in all."""
    groups = {}
    for blob in blobs:
        match = SNAPSHOT_RE.fullmatch(str(blob.get('pathname', '')))
        if not match:
            continue
        group = groups.setdefault(match.group(1), {'uploaded': '', 'urls': []})
        group['urls'].append(blob['url'])
        group['uploaded'] = max(group['uploaded'], str(blob.get('uploadedAt', '')))
    newest_first = sorted(groups, key=lambda k: groups[k]['uploaded'], reverse=True)
    kept = ([active_key] if active_key in groups else []) + [k for k in newest_first if k != active_key]
    kept = set(kept[:keep])
    return [url for key in groups if key not in kept for url in groups[key]['urls']]


def _activate(data: bytes, meta: dict) -> dict:
    """Upload the snapshot, then point atl/latest.json at it. latest.json is written last, so it
    never points to a snapshot that is not there."""
    name = f"atl/snapshot-{meta['snapshot_sha256'][:16]}"
    npz = put(f'{name}.npz', data, content_type='application/octet-stream', allow_overwrite=True)
    latest = {**meta, 'snapshot_url': npz['url'], 'uploaded_at_utc': _utc_now_text()}
    body = json.dumps(latest, indent=2).encode('utf-8')
    put(f'{name}.json', body, content_type='application/json', allow_overwrite=True)
    put(LATEST_PATHNAME, body, content_type='application/json', allow_overwrite=True, cache_max_age=60)
    snap = Snapshot(data)
    with _lock:  # this instance uses the new list at once; others pick it up within ~2 minutes
        _state.update(key=('blob', latest_url()), snap=snap, sha=meta['snapshot_sha256'],
                      info=list_info(latest), none=False, checked=time.time(), error=None)
    return latest


def _cleanup(active_key: str, current_upload: str, log) -> None:
    """Best effort: keep only the last KEEP_SNAPSHOTS snapshots and drop abandoned uploads."""
    try:
        delete(snapshots_to_delete(list_blobs('atl/snapshot-'), active_key))
    except Exception as exc:
        log(f'[ATL] Snapshot cleanup skipped: {exc}')
    try:
        cutoff = datetime.now(timezone.utc) - timedelta(seconds=STALE_UPLOAD_SECONDS)
        stale = []
        for blob in list_blobs(UPLOAD_PREFIX):
            try:
                uploaded = datetime.fromisoformat(str(blob.get('uploadedAt')).replace('Z', '+00:00'))
            except ValueError:
                continue
            if blob.get('url') != current_upload and uploaded < cutoff:
                stale.append(blob['url'])
        delete(stale)
    except Exception as exc:
        log(f'[ATL] Upload cleanup skipped: {exc}')


def build_and_activate(upload_url: str, original_name: str = None, *, min_rows: int = None,
                       log=print) -> dict:
    """Download the uploaded workbook, build and check the snapshot, publish it as the active list.

    Raises AtlBuildError (with an HTTP status) when the list cannot be built; the active list is
    then left as it was. The raw workbook is deleted from Blob in every case.
    """
    if not blob_token():
        raise AtlBuildError('ATL storage is not configured: connect a Vercel Blob store to the '
                            'project (BLOB_READ_WRITE_TOKEN).', 503)
    if not is_upload_url(upload_url):
        raise AtlBuildError("The file URL is not an ATL upload in this project's Blob store.", 400)
    if min_rows is None:
        min_rows = int(os.environ.get('ATL_MIN_ROWS', '') or DEFAULT_MIN_ROWS)

    work_dir = tempfile.mkdtemp(prefix='atl-build-')
    try:
        name = _safe_xlsx_name(original_name or urllib.parse.unquote(urllib.parse.urlsplit(upload_url).path))
        path = os.path.join(work_dir, name)
        try:
            _download(upload_url, path)
        except AtlBuildError:
            raise
        except Exception as exc:
            raise AtlBuildError(f'Could not download the uploaded ATL workbook: {exc}', 502) from exc
        started = time.time()
        try:
            data, meta = build(path, min_rows=min_rows, progress=log)
        except ValueError as exc:
            raise AtlBuildError(str(exc), 422) from exc
        except Exception as exc:
            raise AtlBuildError(f'Could not read the ATL workbook: {exc}', 422) from exc
        finally:
            if os.path.exists(path):
                os.remove(path)
        log(f"[ATL] Snapshot built in {time.time() - started:.0f}s: {meta['total_records']:,} records, "
            f"{len(data) / 1e6:.1f} MB")
        try:
            latest = _activate(data, meta)
        except Exception as exc:
            raise AtlBuildError(f'Could not publish the ATL snapshot: {exc}', 502) from exc
        _cleanup(meta['snapshot_sha256'][:16], upload_url, log)
        return list_info(latest)
    finally:
        shutil.rmtree(work_dir, ignore_errors=True)
        try:
            delete([upload_url])
        except Exception as exc:
            log(f'[ATL] Could not delete the uploaded workbook: {exc}')
