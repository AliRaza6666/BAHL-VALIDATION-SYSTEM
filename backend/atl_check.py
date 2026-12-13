"""ATL FOUND / NOT FOUND check for validated payment rows.

Runs after the existing validation and only adds information: it never changes a row's
PASS/FAIL status, its errors, or the existing Passed/Rejected reports.
"""
from typing import Any, Callable, Dict, List, Optional, Tuple

try:
    from backend import atl_store
    from backend.atl_snapshot import name_check
except ModuleNotFoundError:
    import atl_store
    from atl_snapshot import name_check

# ID columns per profile. These are the identity fields the validator itself checks
# (validate_excel_data, step 4 "Identity validation"):
# - raast lists them in PROFILE_HEADERS and in rules.json "mandatory".
# - web_based and 1link define no ID columns; the validator checks these same two columns
#   only when the uploaded file has them. The ATL check does the same: no column or an empty
#   cell means NOT_APPLICABLE.
ATL_FIELDS = {
    'raast': ('BeneficiaryIdentificationType', 'BeneficiaryIdentificationNo', 'BeneficiaryName'),
    'web_based': ('BeneficiaryIdentificationType', 'BeneficiaryIdentificationNo', 'BeneficiaryName'),
    '1link': ('BeneficiaryIdentificationType', 'BeneficiaryIdentificationNo', 'BeneficiaryName'),
}
ATL_ID_TYPES = {'CNIC', 'NTN'}

FOUND = 'FOUND'
NOT_FOUND = 'NOT_FOUND'
UNABLE_TO_VERIFY = 'UNABLE_TO_VERIFY'
NOT_APPLICABLE = 'NOT_APPLICABLE'
ATL_STATUSES = (FOUND, NOT_FOUND, UNABLE_TO_VERIFY, NOT_APPLICABLE)

Loader = Callable[[], Tuple[Any, Optional[Dict[str, Any]]]]


def _text(value: Any) -> str:
    if value is None:
        return ''
    if isinstance(value, float) and value.is_integer():
        value = int(value)
    return str(value).strip()


def _row_result(status: str, id_type: str = '', atl_id: str = '', atl_name: str = '',
                name_result: str = '') -> Dict[str, str]:
    return {'atl_status': status, 'atl_id_type': id_type, 'atl_id': atl_id, 'atl_name': atl_name,
            'atl_name_check': name_result}


def apply_atl_check(rows: List[Dict[str, Any]], profile: str, loader: Loader = None) -> Dict[str, Any]:
    """Look every row's CNIC/NTN up in the active ATL snapshot.

    Per row: atl_status is FOUND / NOT_FOUND; UNABLE_TO_VERIFY when no ATL list is uploaded, the
    snapshot cannot be loaded, or the ID is invalid; NOT_APPLICABLE when the row has no CNIC/NTN.
    Also atl_id, atl_name and atl_name_check (NTN only, advisory).
    """
    type_field, id_field, name_field = ATL_FIELDS.get(profile, ATL_FIELDS['raast'])
    snap, info, error = None, None, None
    try:
        snap, info = (loader or atl_store.get_snapshot)()
    except Exception as exc:  # a missing or broken ATL must never break validation
        snap, info, error = None, None, str(exc)
    if snap is None and error is None:
        error = 'No ATL list uploaded yet'

    results = []
    for row in rows:
        id_no = _text(row.get(id_field))
        id_type = _text(row.get(type_field))
        if not id_no or (id_type and id_type.upper() not in ATL_ID_TYPES):
            results.append(_row_result(NOT_APPLICABLE))
            continue
        if snap is None:
            results.append(_row_result(UNABLE_TO_VERIFY))
            continue
        try:
            hit = snap.lookup(id_type, id_no)
        except Exception:
            hit = {'status': 'INVALID_ID', 'id_type': id_type.upper()}
        if hit['status'] not in (FOUND, NOT_FOUND):
            results.append(_row_result(UNABLE_TO_VERIFY, hit.get('id_type', '')))
            continue
        name_result = ''
        if hit['status'] == FOUND and hit['id_type'] == 'NTN':
            name_result = name_check(_text(row.get(name_field)), hit['atl_name'])
        results.append(_row_result(hit['status'], hit['id_type'], hit['atl_id'], hit['atl_name'],
                                   name_result))

    counts = {status: 0 for status in ATL_STATUSES}
    for result in results:
        counts[result['atl_status']] += 1
    return {'checked': snap is not None, 'error': error, 'list': info, 'rows': results,
            'counts': counts}


def atl_summary(atl: Dict[str, Any]) -> Dict[str, Any]:
    """The part of the ATL result that goes into the /validate JSON response."""
    counts = atl['counts']
    return {
        'checked': atl['checked'],
        'found': counts[FOUND],
        'not_found': counts[NOT_FOUND],
        'unable_to_verify': counts[UNABLE_TO_VERIFY],
        'not_applicable': counts[NOT_APPLICABLE],
        'list': atl['list'],
        'error': atl['error'],
    }
