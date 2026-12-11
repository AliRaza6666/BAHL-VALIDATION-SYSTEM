"""CLI fallback: convert FBR's ATL workbook into a compact snapshot on your own PC.

Use it when the in-browser "Upload ATL List" fails. Then publish with upload_snapshot.mjs.

Usage (from the project root):
    py scripts/atl/build_snapshot.py ATL_IT.xlsx out [--fbr-date 2026-12-08] [--min-rows 8000000]

Writes out/atl_snapshot.npz and out/meta.json. Exits with code 1 if the integrity checks fail,
so a broken or partial workbook never gets uploaded.
"""
import argparse
import json
import os
import sys
import time

sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", ".."))
from backend.atl_snapshot import build  # noqa: E402


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("xlsx")
    ap.add_argument("out_dir")
    ap.add_argument("--fbr-date", default=None, help="'Updated on' date shown on the FBR page")
    ap.add_argument("--min-rows", type=int, default=8_000_000)
    a = ap.parse_args()

    t = time.time()
    print(f"Reading {a.xlsx} ...")
    try:
        data, meta = build(a.xlsx, min_rows=a.min_rows, fbr_updated_on=a.fbr_date)
    except ValueError as e:
        print(f"FAILED: {e}")
        sys.exit(1)
    os.makedirs(a.out_dir, exist_ok=True)
    with open(os.path.join(a.out_dir, "atl_snapshot.npz"), "wb") as f:
        f.write(data)
    with open(os.path.join(a.out_dir, "meta.json"), "w") as f:
        json.dump(meta, f, indent=2)
    print(json.dumps(meta, indent=2))
    print(f"Done in {time.time() - t:.0f}s, snapshot {len(data) / 1e6:.1f} MB")


if __name__ == "__main__":
    main()
