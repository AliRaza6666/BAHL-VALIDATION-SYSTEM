"""ATL snapshot: build a compact file from FBR's ATL workbook, load it, and look IDs up.

Snapshot layout (one compressed .npz):
  cnic        uint64, sorted   13-digit CNICs (individuals)
  ntn         uint32, sorted   NTN key = (letter_index * 10^7 + 7 digits) * 10 + check_digit
                               letter_index is 0 for plain numeric NTNs, A=1 ... Z=26
  ntn_names   uint8            UTF-8 "NAME\tBUSINESS_NAME" strings, joined
  ntn_off     uint32           offsets into ntn_names (len = len(ntn) + 1)
  other       uint8            JSON {id: name} for passports and other IDs
  meta        uint8            JSON metadata (counts, sha256, dates)

Names are stored only for NTN and other IDs (companies, AOPs, organisations).
CNIC names (7.9M people) are left out to keep the file small.
"""
from __future__ import annotations

import hashlib
import io
import json
import re
from array import array
from datetime import datetime, timezone

import numpy as np

CNIC_RE = re.compile(r"\d{13}")
ATL_NTN_RE = re.compile(r"([A-Z]\d{6}|\d{7})(?:-(\d))?")


def _ntn_core(core: str) -> int:
    """'1726897' -> 1726897, 'J000744' -> 10*10^7 + 744."""
    if core[0].isalpha():
        return (ord(core[0]) - 64) * 10**7 + int(core[1:])
    return int(core)


def format_ntn(key: int) -> str:
    core, check = divmod(int(key), 10)
    letter, digits = divmod(core, 10**7)
    head = (chr(64 + letter) + f"{digits:06d}") if letter else f"{digits:07d}"
    return f"{head}-{check}"


# ---------------------------------------------------------------- build

def build(xlsx_path: str, *, min_rows: int = 8_000_000, fbr_updated_on: str | None = None,
          progress=print):
    """Parse the ATL workbook and return (npz_bytes, meta). Raises ValueError on failed checks."""
    from python_calamine import CalamineWorkbook

    sha = hashlib.sha256()
    with open(xlsx_path, "rb") as fh:
        for chunk in iter(lambda: fh.read(1 << 20), b""):
            sha.update(chunk)

    wb = CalamineWorkbook.from_path(xlsx_path)
    cnic = array("Q")
    ntn_rows: dict[int, str] = {}
    other: dict[str, str] = {}
    total = unparsed = 0
    sheets_used = []

    for sheet_name in wb.sheet_names:
        rows = wb.get_sheet_by_name(sheet_name).iter_rows()
        header = next(rows, None)
        if not header:
            continue
        cols = [str(c).strip().upper() for c in header]
        if "NTN" not in cols:
            raise ValueError(f"Sheet {sheet_name}: no NTN column in header {cols}")
        i_id = cols.index("NTN")
        i_name = cols.index("NAME") if "NAME" in cols else None
        i_bus = cols.index("BUSINESS_NAME") if "BUSINESS_NAME" in cols else None
        sheets_used.append(sheet_name)
        count = 0
        for r in rows:
            raw = str(r[i_id]).upper() if i_id < len(r) else ""
            if not raw.strip():
                continue
            count += 1
            name = None
            for part in raw.split("/"):
                p = part.replace(" ", "").strip()
                if not p:
                    continue
                if CNIC_RE.fullmatch(p):
                    cnic.append(int(p))
                    continue
                if name is None:
                    nm = str(r[i_name]).strip() if i_name is not None and i_name < len(r) else ""
                    bz = str(r[i_bus]).strip() if i_bus is not None and i_bus < len(r) else ""
                    name = f"{nm}\t{bz}"
                m = ATL_NTN_RE.fullmatch(p)
                if m:
                    key = _ntn_core(m.group(1)) * 10 + (int(m.group(2)) if m.group(2) else 0)
                    ntn_rows.setdefault(key, name)
                elif re.fullmatch(r"[A-Z0-9]{5,20}", p):
                    other.setdefault(p, name)
                else:
                    unparsed += 1
        total += count
        progress(f"  {sheet_name}: {count:,} rows")

    cnic_arr = np.unique(np.frombuffer(cnic, dtype=np.uint64))
    ntn_keys = np.array(sorted(ntn_rows), dtype=np.uint32)
    blobs = [ntn_rows[int(k)].encode("utf-8") for k in ntn_keys]
    offsets = np.zeros(len(blobs) + 1, dtype=np.uint32)
    offsets[1:] = np.cumsum([len(b) for b in blobs], dtype=np.uint64)
    names = np.frombuffer(b"".join(blobs), dtype=np.uint8)

    # Integrity checks: a bad workbook must never replace a good snapshot.
    problems = []
    if total < min_rows:
        problems.append(f"only {total:,} rows, expected at least {min_rows:,}")
    if len(cnic_arr) == 0 or len(ntn_keys) == 0:
        problems.append("no CNIC or no NTN entries found")
    if total and unparsed / total > 0.01:
        problems.append(f"{unparsed:,} IDs could not be parsed (>1%)")
    if problems:
        raise ValueError("ATL integrity check failed: " + "; ".join(problems))

    meta = {
        "source_file": xlsx_path.replace("\\", "/").rsplit("/", 1)[-1],
        "source_sha256": sha.hexdigest(),
        "fbr_updated_on": fbr_updated_on,
        "built_at_utc": datetime.now(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ"),
        "sheets": len(sheets_used),
        "total_records": total,
        "unique_cnic": int(len(cnic_arr)),
        "unique_ntn": int(len(ntn_keys)),
        "other_ids": len(other),
        "unparsed_ids": unparsed,
    }
    buf = io.BytesIO()
    np.savez_compressed(
        buf, cnic=cnic_arr, ntn=ntn_keys, ntn_names=names, ntn_off=offsets,
        other=np.frombuffer(json.dumps(other).encode("utf-8"), dtype=np.uint8),
        meta=np.frombuffer(json.dumps(meta).encode("utf-8"), dtype=np.uint8),
    )
    data = buf.getvalue()
    meta["snapshot_sha256"] = hashlib.sha256(data).hexdigest()
    meta["snapshot_bytes"] = len(data)
    return data, meta


# ---------------------------------------------------------------- lookup

NAME_STOPWORDS = {"PVT", "PRIVATE", "LTD", "LIMITED", "M/S", "MS", "THE", "AND", "OF", "SMC",
                  "CO", "COMPANY", "&", "(PVT)", "(SMC-PVT)", "INC", "LLC"}


def _tokens(s: str) -> set[str]:
    words = re.sub(r"[^A-Z0-9 ]", " ", s.upper()).split()
    return {w for w in words if w not in NAME_STOPWORDS and len(w) > 1}


def name_check(beneficiary: str, atl_name: str | None) -> str:
    """Advisory only: MATCH / PARTIAL / MISMATCH / '' (no ATL name to compare)."""
    if not atl_name or not beneficiary or not str(beneficiary).strip():
        return ""
    b = _tokens(str(beneficiary))
    a = _tokens(atl_name.replace("\t", " "))
    if not b:
        return ""
    if b <= a:
        return "MATCH"
    return "PARTIAL" if b & a else "MISMATCH"


def normalize_id(raw) -> str:
    if raw is None:
        return ""
    if isinstance(raw, float) and raw.is_integer():
        raw = int(raw)  # Excel keeps 1726897 as 1726897.0
    return re.sub(r"[\s\-]", "", str(raw)).upper()


class Snapshot:
    def __init__(self, data: bytes):
        z = np.load(io.BytesIO(data))
        self.cnic = z["cnic"]
        self.ntn = z["ntn"]
        self.names = z["ntn_names"].tobytes()
        self.off = z["ntn_off"]
        self.other = json.loads(z["other"].tobytes().decode("utf-8"))
        self.meta = json.loads(z["meta"].tobytes().decode("utf-8"))

    def _ntn_name(self, idx: int) -> str:
        return self.names[int(self.off[idx]):int(self.off[idx + 1])].decode("utf-8")

    def _ntn_range(self, core: int):
        lo = np.searchsorted(self.ntn, np.uint32(core * 10), "left")
        hi = np.searchsorted(self.ntn, np.uint32(core * 10 + 9), "right")
        return int(lo), int(hi)

    def _ntn_exact(self, key: int):
        i = int(np.searchsorted(self.ntn, np.uint32(key)))
        return i if i < len(self.ntn) and int(self.ntn[i]) == key else None

    def lookup(self, id_type, raw_id) -> dict:
        """Return {status, id_type, atl_id, atl_name}. status: FOUND / NOT_FOUND / INVALID_ID."""
        s = normalize_id(raw_id)
        t = str(id_type or "").strip().upper()
        res = {"status": "INVALID_ID", "id_type": t or "", "normalized_id": s,
               "atl_id": "", "atl_name": ""}
        if not s:
            return res

        if CNIC_RE.fullmatch(s):
            res["id_type"] = "CNIC"
            i = int(np.searchsorted(self.cnic, np.uint64(int(s))))
            found = i < len(self.cnic) and int(self.cnic[i]) == int(s)
            res.update(status="FOUND" if found else "NOT_FOUND", atl_id=s if found else "")
            return res
        if t == "CNIC":
            return res  # declared CNIC but not 13 digits -> INVALID_ID

        # NTN forms: 'J000744', 'J0007446', '1726897', '17268974', '92' (Excel dropped zeros)
        lookup = None  # ("range", core) when no check digit, ("exact", key) when it has one
        m = re.fullmatch(r"([A-Z])(\d{6})(\d)?", s)
        if m:
            core = (ord(m.group(1)) - 64) * 10**7 + int(m.group(2))
            lookup = ("exact", core * 10 + int(m.group(3))) if m.group(3) else ("range", core)
        elif re.fullmatch(r"\d{1,7}", s):
            lookup = ("range", int(s))
        elif re.fullmatch(r"\d{8}", s):
            lookup = ("exact", int(s[:7]) * 10 + int(s[7]))
        if lookup:
            res["id_type"] = "NTN"
            kind, val = lookup
            if kind == "range":
                lo, hi = self._ntn_range(val)
                idx = lo if hi > lo else None
            else:
                idx = self._ntn_exact(val)
            if idx is None:
                res["status"] = "NOT_FOUND"
                return res
            name = self._ntn_name(idx)
            res.update(status="FOUND", atl_id=format_ntn(int(self.ntn[idx])),
                       atl_name=" / ".join(x for x in name.split("\t") if x.strip()))
            return res

        if re.fullmatch(r"[A-Z0-9]{5,20}", s):
            name = self.other.get(s)
            res.update(id_type=t or "OTHER", status="FOUND" if name is not None else "NOT_FOUND",
                       atl_id=s if name is not None else "",
                       atl_name=" / ".join(x for x in (name or "").split("\t") if x.strip()))
        return res
