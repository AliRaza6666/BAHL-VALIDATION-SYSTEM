# ATL FOUND / NOT FOUND (snapshot in Vercel Blob, no database)

After the existing validation, every row's CNIC/NTN is looked up in FBR's Active Taxpayer List
(ATL). Two extra reports are offered next to Passed/Rejected: **ATL Found** and **ATL Not Found**.
Validation rules, PASS/REJECT, and the Passed/Rejected reports are unchanged; the ATL check only
adds information.

## How it works

```
Browser "Upload ATL List" (.xlsx, ~170 MB)
   │  upload() from @vercel/blob/client, token from POST /api/atl/upload-token (api/atl/upload-token.js)
   ▼
Vercel Blob  atl/uploads/<name>-<random>.xlsx
   │  POST /api/atl/build {url}  (backend/app.py -> backend/atl_store.py)
   │    download to /tmp, build(min_rows=8,000,000), integrity checks
   ▼
Vercel Blob  atl/snapshot-<hash16>.npz (~26 MB) + .json, then atl/latest.json (pointer, 60 s cache)
   │  raw .xlsx deleted; only the last 2 snapshots kept
   ▼
/api/validate loads the snapshot once per instance (re-checks latest.json every 60 s)
and looks rows up in memory (binary search)
```

- The workbook goes from the browser straight to Blob: Vercel functions cannot receive bodies over
  4.5 MB.
- If the integrity checks fail (fewer than 8,000,000 rows, no NTN column, more than 1% unreadable
  IDs), the error is shown and the previous list stays active. latest.json is only written after
  the new snapshot is uploaded.
- The instance that ran the build uses the new list at once; other instances within about 2 minutes.
- `backend/atl_snapshot.py` is `vender/atl-checker/api/_atl/snapshot.py`, unchanged.

## Per-row result

| Field | Values |
|---|---|
| `atl_status` | `FOUND`, `NOT_FOUND`; `UNABLE_TO_VERIFY` when no ATL list is uploaded, the snapshot cannot load, or the ID is invalid; `NOT_APPLICABLE` when the row has no CNIC/NTN |
| `atl_id` | ID as listed in the ATL, e.g. `1726897-4` (NTN check digit restored, leading zeros restored) |
| `atl_name` | NTN only: `NAME / BUSINESS_NAME` from the ATL (CNIC names are not stored) |
| `atl_name_check` | NTN only, advisory: `MATCH` / `PARTIAL` / `MISMATCH` against BeneficiaryName |

ID columns: `BeneficiaryIdentificationType` and `BeneficiaryIdentificationNo`, the same fields the
validator checks. raast defines them (`PROFILE_HEADERS`, rules.json `mandatory`); web_based and
1link do not, so their rows are `NOT_APPLICABLE` unless the uploaded file has these columns (the
validator behaves the same way).

ATL Found / ATL Not Found workbooks: the original columns, `Validation Status`, `Original Row`,
`ATL_STATUS`, `ATL_ID`, `ATL_NAME`, `NAME_CHECK`, plus an "ATL List" sheet saying which list was
used. Rows that are `UNABLE_TO_VERIFY` or `NOT_APPLICABLE` are in neither report. The `/validate`
JSON also has an `atl` block with the counts.

## Routes (no auth checks, by decision; the existing client-side login is unchanged)

| Route | Runtime | Purpose |
|---|---|---|
| `POST /api/atl/upload-token` | Node (`api/atl/upload-token.js`) | `handleUpload`: client tokens for `atl/uploads/*.xlsx` only, max 300 MB |
| `POST /api/atl/build` | Python | build + activate; only accepts `atl/uploads/` URLs of this project's own store |
| `GET /api/atl/status` | Python | active list: file name, upload time (PKT), total records, CNIC and NTN counts |
| `GET /api/download/atl-found/<id>`, `/api/download/atl-not-found/<id>` | Python | the two reports |

Anyone who can reach the site can replace the active ATL list (the integrity checks still apply).

## Vercel setup (one time)

1. Vercel dashboard > the project > **Storage** > **Create Database** > **Blob**. Choose
   **Public** access (the code writes public blobs; the ATL is public FBR data). Pick a region
   close to the functions.
2. Connect the store to the project for Production, Preview and Development. Vercel adds
   `BLOB_READ_WRITE_TOKEN` to the project's environment variables. No other variable is needed:
   the app derives the `atl/latest.json` URL from the token.
3. Settings > Functions: check that **Fluid compute** is enabled (default for new projects).
   `vercel.json` asks for `maxDuration: 300` for the Python function. Memory stays at the
   default 2 GB; memory cannot be set in vercel.json. Measured locally with the real ATL
   (8,237,006 records): 54-60 s, peak 690 MB working set / 924 MB committed.
4. Redeploy so the functions get the token.

Optional variables: `ATL_LATEST_URL` (override the pointer URL), `ATL_MIN_ROWS` (integrity
minimum, default 8,000,000; do not lower it in production).

### Plan limits

| | Hobby | Pro |
|---|---|---|
| Function memory | 2 GB, fixed | 2 GB default, up to 4 GB |
| Max duration (Fluid compute) | 300 s | 800 s |
| Blob storage / transfer included | 1 GB / 10 GB per month | usage-based |
| Blob advanced operations included | 2,000 per month | usage-based |

One ATL update uses about 30 advanced operations (multipart upload of the workbook, three
snapshot writes, two list calls); deletes are free. Storage in use: 2 snapshots x ~26 MB, plus the
raw workbook for the length of a build. Hobby is for non-commercial use only; a client deployment
should be on Pro.

## Fallback: build on your PC (CLI)

Use this when the in-browser upload fails (for example a slow connection):

```powershell
py -m pip install -r backend\requirements.txt
npm install                                           # project root: installs @vercel/blob
py scripts\atl\build_snapshot.py ATL_IT.xlsx out --fbr-date 2026-12-08
$env:BLOB_READ_WRITE_TOKEN = "..."                    # Vercel > Storage > the store > .env.local
node scripts\atl\upload_snapshot.mjs out
```

It writes the same `atl/latest.json`; the site picks it up within about 2 minutes. Roll back to an
older snapshot (the in-app build keeps the last 2):
`node scripts\atl\upload_snapshot.mjs --rollback https://<store>.public.blob.vercel-storage.com/atl/snapshot-<hash>.npz`

## Local development

The in-browser upload needs the Node token route, which runs on Vercel (or `vercel dev`), not
under `py app.py`. Locally, build a snapshot with the CLI and point the backend at it:

```powershell
py scripts\atl\build_snapshot.py ATL_IT.xlsx out
$env:ATL_SNAPSHOT_PATH = "$PWD\out\atl_snapshot.npz"; py app.py
```

## Data rule

The FBR ATL workbook and its snapshot are public FBR data and may be stored in Vercel Blob.
Payment files are never stored in Blob; they are processed in memory by the existing
`/api/validate` function as before. Tests use a dummy ATL workbook only
(`backend/tests/test_atl_simple.py`).
