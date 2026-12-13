"""ATL FOUND / NOT FOUND feature: snapshot in Vercel Blob, no database.

Uses a tiny dummy ATL workbook built with build(..., min_rows=1). No network: the Vercel Blob
calls are replaced with fakes.
"""
import io
import json
import shutil
import sys
import tempfile
import urllib.error
from pathlib import Path

import openpyxl
import pytest

ROOT = Path(__file__).resolve().parents[2]
if str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))

from backend import atl_store  # noqa: E402
from backend.app import PROFILE_HEADERS, app as flask_app, load_rules, validate_excel_data  # noqa: E402
from backend.atl_check import ATL_FIELDS, apply_atl_check  # noqa: E402
from backend.atl_snapshot import build  # noqa: E402

FAKE_TOKEN = 'vercel_blob_rw_TestStore123_secretvalue'
STORE_HOST = 'https://TestStore123.public.blob.vercel-storage.com'
UPLOAD_URL = f'{STORE_HOST}/atl/uploads/ATL_IT-a1B2c3.xlsx'

# Dummy ATL: same layout as FBR's workbook (SR_NO, NTN, NAME, BUSINESS_NAME), two sheets.
ATL_SHEETS = {
    'IT_1': [
        (1, '1726897-4', 'FAMILY PLANNING ASSOCIATION OF PAKISTAN', ''),
        (2, 'J000744-6', 'DUMMY TRADING CO', 'DUMMY TRADERS (PVT) LTD'),
        (3, '0000092-2', 'TEST WELFARE TRUST', ''),
        (4, '9999911111111', 'DUMMY PERSON ONE', ''),
        (5, '0226134 / 9999922222222', 'DUAL ID AOP', ''),
    ],
    'IT_2': [
        (6, '9999933333333', 'DUMMY PERSON TWO', ''),
    ],
}


def write_dummy_atl(path: Path) -> Path:
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    for title, rows in ATL_SHEETS.items():
        ws = wb.create_sheet(title)
        ws.append(['SR_NO', 'NTN', 'NAME', 'BUSINESS_NAME'])
        for row in rows:
            ws.append(list(row))
    wb.save(path)
    return path


@pytest.fixture(scope='module')
def dummy_atl(tmp_path_factory):
    folder = tmp_path_factory.mktemp('atl')
    xlsx = write_dummy_atl(folder / 'dummy_atl.xlsx')
    data, meta = build(str(xlsx), min_rows=1, progress=lambda *_: None)
    npz = folder / 'atl_snapshot.npz'
    npz.write_bytes(data)
    return {'xlsx': xlsx, 'npz': npz, 'data': data, 'meta': meta}


@pytest.fixture(autouse=True)
def isolated_atl(monkeypatch, tmp_path):
    for name in ('ATL_SNAPSHOT_PATH', 'BLOB_READ_WRITE_TOKEN', 'ATL_LATEST_URL', 'ATL_MIN_ROWS',
                 'VERCEL_BLOB_API_URL'):
        monkeypatch.delenv(name, raising=False)
    monkeypatch.setattr(tempfile, 'tempdir', str(tmp_path))

    def no_network(*args, **kwargs):
        raise AssertionError('unexpected network call')

    monkeypatch.setattr(atl_store, '_fetch', no_network)
    monkeypatch.setattr(atl_store, '_api', no_network)
    monkeypatch.setattr(atl_store, '_download', no_network)
    atl_store.reset_cache()
    yield
    atl_store.reset_cache()


@pytest.fixture
def with_atl(monkeypatch, dummy_atl):
    monkeypatch.setenv('ATL_SNAPSHOT_PATH', str(dummy_atl['npz']))
    return dummy_atl


@pytest.fixture
def client():
    flask_app.config['TESTING'] = True
    return flask_app.test_client()


def raast_row(name, id_type, id_no, n=1):
    return {
        'Amount': '100', 'BeneficiaryBankCode': '001',
        'BeneficiaryIBAN': f'PK36SCBL00000011234567{n:02d}', 'BeneficiaryName': name,
        'BeneficiaryCode': f'B{n}', 'ReferenceField1': 'R1', 'ReferenceField2': 'R2',
        'BeneficiaryEmail': 'test@example.com', 'BeneficiaryMobile': '03112753114',
        'BeneficiaryIdentificationType': id_type, 'BeneficiaryIdentificationNo': id_no,
        'ProductTypeCode': 'P1',
    }


# ---------------------------------------------------------------- lookups through apply_atl_check

@pytest.mark.parametrize('id_type, id_no, status, atl_id', [
    ('NTN', '1726897', 'FOUND', '1726897-4'),        # no check digit -> found with it
    ('NTN', '17268974', 'FOUND', '1726897-4'),       # with check digit
    ('NTN', '1726897-4', 'FOUND', '1726897-4'),      # with check digit and dash
    ('NTN', '1726897-5', 'NOT_FOUND', ''),           # wrong check digit
    ('NTN', 'J000744-6', 'FOUND', 'J000744-6'),      # letter NTN
    ('NTN', 'J000744', 'FOUND', 'J000744-6'),        # letter NTN without check digit
    ('NTN', '92', 'FOUND', '0000092-2'),             # Excel dropped the leading zeros
    ('CNIC', '99999-1111111-1', 'FOUND', '9999911111111'),  # CNIC with dashes
    ('CNIC', '9999911111111', 'FOUND', '9999911111111'),    # CNIC without dashes
    ('CNIC', '9999922222222', 'FOUND', '9999922222222'),    # second ID of a two-ID record
    ('CNIC', '9999933333333', 'FOUND', '9999933333333'),    # second sheet
    ('CNIC', '9999900000000', 'NOT_FOUND', ''),
    ('CNIC', '12345', 'UNABLE_TO_VERIFY', ''),       # invalid ID
    ('NTN', '1234/5678', 'UNABLE_TO_VERIFY', ''),    # invalid ID (malformed)
    ('', '', 'NOT_APPLICABLE', ''),                  # no CNIC/NTN on the row
    ('PASSPORT', 'AB1234567', 'NOT_APPLICABLE', ''),  # not a CNIC/NTN
])
def test_atl_lookup_cases(with_atl, id_type, id_no, status, atl_id):
    atl = apply_atl_check([raast_row('Someone', id_type, id_no)], 'raast')
    assert atl['checked'] is True
    row = atl['rows'][0]
    assert row['atl_status'] == status
    assert row['atl_id'] == atl_id


def test_ntn_name_and_name_check(with_atl):
    atl = apply_atl_check([
        raast_row('FAMILY PLANNING', 'NTN', '1726897', 1),
        raast_row('Completely Different', 'NTN', '1726897', 2),
        raast_row('DUMMY TRADERS', 'NTN', 'J000744-6', 3),
        raast_row('DUMMY PERSON ONE', 'CNIC', '9999911111111', 4),
    ], 'raast')
    rows = atl['rows']
    assert rows[0]['atl_name'] == 'FAMILY PLANNING ASSOCIATION OF PAKISTAN'
    assert rows[0]['atl_name_check'] == 'MATCH'
    assert rows[1]['atl_name_check'] == 'MISMATCH'
    assert rows[2]['atl_name'] == 'DUMMY TRADING CO / DUMMY TRADERS (PVT) LTD'
    assert rows[2]['atl_name_check'] == 'MATCH'
    assert rows[3]['atl_name'] == '' and rows[3]['atl_name_check'] == ''  # NTN only


def test_atl_fields_are_the_validator_identity_fields():
    rules = load_rules()
    for profile in ('raast', 'web_based', '1link'):
        assert ATL_FIELDS[profile][:2] == ('BeneficiaryIdentificationType', 'BeneficiaryIdentificationNo')
    for field in ATL_FIELDS['raast'][:2]:
        assert field in PROFILE_HEADERS['raast']
        assert field in rules['profiles']['raast']['mandatory']


def test_profiles_without_id_columns_are_not_applicable(with_atl):
    web_row = {'Amount': '100', 'BeneficiaryAccountNo': '123456', 'BeneficiaryName': 'A'}
    link_row = {'Amount': '100', 'BeneficiaryAccountNumber': '123456', 'BeneficiaryName': 'B'}
    assert [r['atl_status'] for r in apply_atl_check([web_row], 'web_based')['rows']] == ['NOT_APPLICABLE']
    assert [r['atl_status'] for r in apply_atl_check([link_row], '1link')['rows']] == ['NOT_APPLICABLE']


def test_1link_file_with_id_columns_is_checked(with_atl):
    row = {'Amount': '100', 'BeneficiaryAccountNumber': '123456', 'BeneficiaryName': 'FAMILY PLANNING',
           'BeneficiaryIdentificationType': 'NTN', 'BeneficiaryIdentificationNo': '17268974'}
    result = apply_atl_check([row], '1link')['rows'][0]
    assert result['atl_status'] == 'FOUND' and result['atl_id'] == '1726897-4'


def test_no_atl_uploaded_is_unable_to_verify():
    atl = apply_atl_check([raast_row('X', 'CNIC', '9999911111111'), raast_row('Y', '', '', 2)], 'raast')
    assert atl['checked'] is False
    assert atl['error'] == 'No ATL list uploaded yet'
    assert [r['atl_status'] for r in atl['rows']] == ['UNABLE_TO_VERIFY', 'NOT_APPLICABLE']


def test_snapshot_load_failure_is_unable_to_verify():
    def broken():
        raise RuntimeError('ATL list could not be loaded: boom')

    atl = apply_atl_check([raast_row('X', 'NTN', '1726897')], 'raast', loader=broken)
    assert atl['checked'] is False and 'boom' in atl['error']
    assert atl['rows'][0]['atl_status'] == 'UNABLE_TO_VERIFY'


# ---------------------------------------------------------------- /validate and reports

PAYMENT_ROWS = [
    raast_row('FAMILY PLANNING', 'NTN', '1726897', 1),    # FAIL (NTN must be 8 chars), ATL FOUND
    raast_row('FAMILY PLANNING', 'NTN', '17268974', 2),   # PASS, ATL FOUND
    raast_row('DUMMY PERSON ONE', 'CNIC', '9999911111111', 3),  # PASS, ATL FOUND
    raast_row('NOT LISTED', 'CNIC', '9999900000000', 4),  # PASS, ATL NOT_FOUND
    raast_row('BAD CNIC', 'CNIC', '12345', 5),            # FAIL, UNABLE_TO_VERIFY
    raast_row('WRONG CHECK', 'NTN', '1726897-5', 6),      # FAIL, ATL NOT_FOUND
]


def payment_workbook(rows=PAYMENT_ROWS) -> bytes:
    headers = PROFILE_HEADERS['raast']
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.append(headers)
    for row in rows:
        ws.append([row[h] for h in headers])
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def post_validate(client, data: bytes = None):
    data = data or payment_workbook()
    response = client.post('/api/validate', data={
        'file': (io.BytesIO(data), 'payments.xlsx'), 'profile': 'auto'},
        content_type='multipart/form-data')
    assert response.status_code == 200, response.get_data(as_text=True)
    return response.get_json()


def sheet_values(xlsx: bytes, sheet=None):
    wb = openpyxl.load_workbook(io.BytesIO(xlsx))
    ws = wb[sheet] if sheet else wb.worksheets[0]
    return [[cell.value for cell in row] for row in ws.iter_rows()]


def download(client, kind, file_id) -> bytes:
    response = client.get(f'/api/download/{kind}/{file_id}')
    assert response.status_code == 200
    return response.data


def test_validate_with_atl_adds_two_reports(client, with_atl):
    data = post_validate(client)
    assert data['profile'] == 'raast'
    assert data['atl']['checked'] is True
    assert (data['atl']['found'], data['atl']['not_found'], data['atl']['unable_to_verify'],
            data['atl']['not_applicable']) == (3, 2, 1, 0)
    assert data['atl']['list']['source_file'] == 'dummy_atl.xlsx'

    extra = ['Validation Status', 'Original Row', 'ATL_STATUS', 'ATL_ID', 'ATL_NAME', 'NAME_CHECK']
    found = sheet_values(download(client, 'atl-found', data['file_id']))
    assert found[0] == PROFILE_HEADERS['raast'] + extra
    by_code = {row[4]: row for row in found[1:]}
    assert set(by_code) == {'B1', 'B2', 'B3'}
    family = by_code['B1']
    assert family[3] == 'FAMILY PLANNING' and family[10] == '1726897'
    assert family[-6:] == ['FAIL', 2, 'FOUND', '1726897-4', 'FAMILY PLANNING ASSOCIATION OF PAKISTAN', 'MATCH']
    assert by_code['B2'][-6] == 'PASS'

    not_found = sheet_values(download(client, 'atl-not-found', data['file_id']))
    assert {row[4] for row in not_found[1:]} == {'B4', 'B6'}
    assert all(row[-4] == 'NOT_FOUND' for row in not_found[1:])

    info = dict(sheet_values(download(client, 'atl-found', data['file_id']), 'ATL List')[1:])
    assert info['ATL list file'] == 'dummy_atl.xlsx'
    assert info['ATL total records'] == 6


def test_no_atl_uploaded_keeps_pass_reject(client):
    data = post_validate(client)
    expected = validate_excel_data(
        [{h: r[h] for h in PROFILE_HEADERS['raast']} for r in PAYMENT_ROWS],
        PROFILE_HEADERS['raast'], 'raast', load_rules())
    assert [r['status'] for r in data['results']] == [r['status'] for r in expected]
    assert data['summary']['passed'] == sum(r['status'] == 'PASS' for r in expected) == 3
    assert data['summary']['rejected'] == 3
    assert data['atl']['checked'] is False
    assert data['atl']['unable_to_verify'] == 6
    assert len(sheet_values(download(client, 'atl-found', data['file_id']))) == 1  # header only


def test_atl_never_changes_validation_or_existing_reports(client, monkeypatch, dummy_atl):
    without = post_validate(client)
    monkeypatch.setenv('ATL_SNAPSHOT_PATH', str(dummy_atl['npz']))
    atl_store.reset_cache()
    with_list = post_validate(client)
    assert with_list['atl']['checked'] is True and without['atl']['checked'] is False

    assert with_list['results'] == without['results']
    assert with_list['summary'] == without['summary']
    for kind in ('passed', 'rejected'):
        assert (sheet_values(download(client, kind, with_list['file_id']))
                == sheet_values(download(client, kind, without['file_id'])))
    assert 'ATL_STATUS' not in sheet_values(download(client, 'passed', with_list['file_id']))[0]


def test_atl_download_unknown_file_id(client):
    assert client.get('/api/download/atl-found/nope').status_code == 404
    assert client.get('/download/atl-not-found/nope').status_code == 404


# ---------------------------------------------------------------- store helpers

def test_store_id_and_latest_url(monkeypatch):
    assert atl_store.latest_url() == '' and atl_store.is_configured() is False
    monkeypatch.setenv('BLOB_READ_WRITE_TOKEN', FAKE_TOKEN)
    assert atl_store.store_id() == 'TestStore123'
    assert atl_store.latest_url() == f'{STORE_HOST}/atl/latest.json'
    monkeypatch.setenv('ATL_LATEST_URL', 'https://example.test/latest.json')
    assert atl_store.latest_url() == 'https://example.test/latest.json'


@pytest.mark.parametrize('url, ok', [
    (UPLOAD_URL, True),
    ('https://teststore123.public.blob.vercel-storage.com/atl/uploads/ATL%20IT-x.xlsx', True),
    ('http://TestStore123.public.blob.vercel-storage.com/atl/uploads/a.xlsx', False),
    ('https://other.public.blob.vercel-storage.com/atl/uploads/a.xlsx', False),
    (f'{STORE_HOST}/atl/snapshot-0123456789abcdef.npz', False),
    (f'{STORE_HOST}/atl/uploads/sub/a.xlsx', False),
    (f'{STORE_HOST}/atl/uploads/a.exe', False),
    (f'{UPLOAD_URL}?x=1', False),
    ('https://169.254.169.254/atl/uploads/a.xlsx', False),
])
def test_only_own_store_uploads_are_accepted(monkeypatch, url, ok):
    monkeypatch.setenv('BLOB_READ_WRITE_TOKEN', FAKE_TOKEN)
    assert atl_store.is_upload_url(url) is ok


def test_snapshots_to_delete_keeps_active_and_newest():
    def blob(key, ext, day):
        return {'pathname': f'atl/snapshot-{key}.{ext}', 'url': f'{STORE_HOST}/atl/snapshot-{key}.{ext}',
                'uploadedAt': f'2026-12-{day:02d}T00:00:00.000Z'}

    keys = {'a' * 16: 1, 'b' * 16: 2, 'c' * 16: 3, 'd' * 16: 4}
    blobs = [blob(k, ext, d) for k, d in keys.items() for ext in ('npz', 'json')]
    blobs.append({'pathname': 'atl/latest.json', 'url': f'{STORE_HOST}/atl/latest.json', 'uploadedAt': ''})
    # active = newest: keep d and c
    assert sorted(atl_store.snapshots_to_delete(blobs, 'd' * 16)) == sorted(
        b['url'] for b in blobs if b['pathname'].startswith(('atl/snapshot-aaaa', 'atl/snapshot-bbbb')))
    # active = an old one (after a rollback): keep it and the newest
    deleted = atl_store.snapshots_to_delete(blobs, 'a' * 16)
    assert not any('aaaa' in u or 'dddd' in u for u in deleted) and any('bbbb' in u for u in deleted)


def test_to_pkt():
    assert atl_store.to_pkt('2026-12-11T09:05:00Z') == '2026-12-11 14:05 PKT'
    assert atl_store.to_pkt('2026-12-11T19:30:00.123Z') == '2026-12-12 00:30 PKT'
    assert atl_store.to_pkt('') == ''


def test_get_snapshot_from_blob_pointer(monkeypatch, dummy_atl):
    monkeypatch.setenv('BLOB_READ_WRITE_TOKEN', FAKE_TOKEN)
    meta = {**dummy_atl['meta'], 'snapshot_url': f'{STORE_HOST}/atl/snapshot-x.npz',
            'uploaded_at_utc': '2026-12-11T09:05:00Z'}
    served = {f'{STORE_HOST}/atl/latest.json': json.dumps(meta).encode(),
              meta['snapshot_url']: dummy_atl['data']}
    monkeypatch.setattr(atl_store, '_fetch', lambda url, timeout=60: served[url])
    snap, info = atl_store.get_snapshot()
    assert snap.lookup('NTN', '1726897')['atl_id'] == '1726897-4'
    assert info['uploaded_at_pkt'] == '2026-12-11 14:05 PKT' and info['unique_ntn'] == 4

    status = atl_store.status()
    assert status['active'] is True and status['list']['source_file'] == 'dummy_atl.xlsx'


def test_get_snapshot_none_uploaded_and_bad_hash(monkeypatch, dummy_atl):
    monkeypatch.setenv('BLOB_READ_WRITE_TOKEN', FAKE_TOKEN)

    def not_found(url, timeout=60):
        raise urllib.error.HTTPError(url, 404, 'Not Found', {}, None)

    monkeypatch.setattr(atl_store, '_fetch', not_found)
    assert atl_store.get_snapshot() == (None, None)
    assert atl_store.status() == {'configured': True, 'active': False, 'list': None, 'error': None}

    atl_store.reset_cache()
    meta = {**dummy_atl['meta'], 'snapshot_sha256': '0' * 64, 'snapshot_url': f'{STORE_HOST}/x.npz'}
    served = {f'{STORE_HOST}/atl/latest.json': json.dumps(meta).encode(), meta['snapshot_url']: dummy_atl['data']}
    monkeypatch.setattr(atl_store, '_fetch', lambda url, timeout=60: served[url])
    with pytest.raises(RuntimeError, match='does not match'):
        atl_store.get_snapshot()


# ---------------------------------------------------------------- build and activate

class FakeBlob:
    def __init__(self, existing=()):
        self.puts, self.deleted, self.existing = [], [], list(existing)

    def put(self, pathname, data, *, content_type, allow_overwrite=False, cache_max_age=None):
        self.puts.append({'pathname': pathname, 'data': data, 'content_type': content_type,
                          'allow_overwrite': allow_overwrite, 'cache_max_age': cache_max_age})
        self.existing.append({'pathname': pathname, 'url': f'{STORE_HOST}/{pathname}',
                              'uploadedAt': '2026-12-11T00:00:00.000Z'})
        return {'url': f'{STORE_HOST}/{pathname}', 'pathname': pathname}

    def delete(self, urls):
        self.deleted.extend(urls)

    def list_blobs(self, prefix):
        return [b for b in self.existing if b['pathname'].startswith(prefix)]


@pytest.fixture
def fake_blob(monkeypatch, dummy_atl):
    monkeypatch.setenv('BLOB_READ_WRITE_TOKEN', FAKE_TOKEN)
    old = {'pathname': 'atl/snapshot-0000000000000001.npz', 'url': f'{STORE_HOST}/atl/snapshot-0000000000000001.npz',
           'uploadedAt': '2026-01-01T00:00:00.000Z'}
    older = {'pathname': 'atl/snapshot-0000000000000000.npz', 'url': f'{STORE_HOST}/atl/snapshot-0000000000000000.npz',
             'uploadedAt': '2025-01-01T00:00:00.000Z'}
    stale = {'pathname': 'atl/uploads/old-x.xlsx', 'url': f'{STORE_HOST}/atl/uploads/old-x.xlsx',
             'uploadedAt': '2025-01-01T00:00:00.000Z'}
    fake = FakeBlob([old, older, stale])
    monkeypatch.setattr(atl_store, 'put', fake.put)
    monkeypatch.setattr(atl_store, 'delete', fake.delete)
    monkeypatch.setattr(atl_store, 'list_blobs', fake.list_blobs)
    monkeypatch.setattr(atl_store, '_download', lambda url, path: shutil.copyfile(dummy_atl['xlsx'], path))
    return fake


def test_build_and_activate(fake_blob):
    info = atl_store.build_and_activate(UPLOAD_URL, 'ATL_IT.xlsx', min_rows=1, log=lambda *_: None)
    assert info['source_file'] == 'ATL_IT.xlsx' and info['total_records'] == 6
    assert info['unique_cnic'] == 3 and info['unique_ntn'] == 4

    key = info['snapshot_sha256'][:16]
    assert [p['pathname'] for p in fake_blob.puts] == [
        f'atl/snapshot-{key}.npz', f'atl/snapshot-{key}.json', 'atl/latest.json']
    latest = fake_blob.puts[-1]
    assert latest['allow_overwrite'] is True and latest['cache_max_age'] == 60
    assert json.loads(latest['data'])['snapshot_url'] == f'{STORE_HOST}/atl/snapshot-{key}.npz'

    assert UPLOAD_URL in fake_blob.deleted                       # raw workbook removed
    assert f'{STORE_HOST}/atl/snapshot-0000000000000000.npz' in fake_blob.deleted  # 3rd oldest
    assert f'{STORE_HOST}/atl/snapshot-0000000000000001.npz' not in fake_blob.deleted  # previous kept
    assert f'{STORE_HOST}/atl/uploads/old-x.xlsx' in fake_blob.deleted  # abandoned upload

    # this instance uses the new list at once, without fetching anything
    snap, current = atl_store.get_snapshot()
    assert current['snapshot_sha256'] == info['snapshot_sha256']
    assert snap.lookup('NTN', '1726897')['status'] == 'FOUND'


def test_failed_build_keeps_previous_list(fake_blob, client, monkeypatch, dummy_atl):
    monkeypatch.setenv('ATL_SNAPSHOT_PATH', str(dummy_atl['npz']))
    before = atl_store.get_snapshot()
    monkeypatch.delenv('ATL_SNAPSHOT_PATH')

    response = client.post('/api/atl/build', json={'url': UPLOAD_URL, 'filename': 'ATL_IT.xlsx'})
    assert response.status_code == 422
    body = response.get_json()
    assert body['success'] is False and 'integrity check failed' in body['message']
    assert fake_blob.puts == []              # nothing published, latest.json untouched
    assert fake_blob.deleted == [UPLOAD_URL]  # raw workbook still removed
    assert atl_store._state['snap'] is before[0]


def test_build_rejects_foreign_url_and_missing_store(client, monkeypatch):
    assert client.post('/atl/build', json={}).status_code == 400
    response = client.post('/api/atl/build', json={'url': UPLOAD_URL})
    assert response.status_code == 503  # no Blob store connected
    monkeypatch.setenv('BLOB_READ_WRITE_TOKEN', FAKE_TOKEN)
    response = client.post('/api/atl/build', json={'url': 'https://example.com/atl/uploads/a.xlsx'})
    assert response.status_code == 400


def test_status_endpoint(client, with_atl):
    body = client.get('/api/atl/status').get_json()
    assert body['success'] is True and body['active'] is True
    assert body['list']['source_file'] == 'dummy_atl.xlsx'
    assert (body['list']['total_records'], body['list']['unique_cnic'], body['list']['unique_ntn']) == (6, 3, 4)


def test_status_endpoint_without_atl(client):
    body = client.get('/atl/status').get_json()
    assert body == {'success': True, 'configured': False, 'active': False, 'list': None, 'error': None}
