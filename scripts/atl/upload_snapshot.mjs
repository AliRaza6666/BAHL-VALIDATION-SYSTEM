// CLI fallback: upload a snapshot built by build_snapshot.py and make it the active ATL list.
//
//   node scripts/atl/upload_snapshot.mjs out/                 upload out/atl_snapshot.npz + activate
//   node scripts/atl/upload_snapshot.mjs --rollback <url>     point latest.json back to an older snapshot
//
// Run `npm install` in the project root first. Needs BLOB_READ_WRITE_TOKEN in the environment
// (Vercel > Storage > your Blob store > .env.local). Writes the same atl/latest.json as the in-app
// "Upload ATL List" build, so the app picks it up within about two minutes, without a redeploy.
// Snapshots are named by their hash; only atl/latest.json is replaced, and only after the
// snapshot upload succeeded. The in-app build keeps the last 2 snapshots and deletes older ones.
import { put, head } from "@vercel/blob";
import fs from "node:fs";
import path from "node:path";

if (!process.env.BLOB_READ_WRITE_TOKEN) {
  console.error("BLOB_READ_WRITE_TOKEN is not set");
  process.exit(1);
}

async function writeLatest(latest) {
  const res = await put("atl/latest.json", JSON.stringify(latest, null, 2), {
    access: "public",
    addRandomSuffix: false,
    allowOverwrite: true,
    cacheControlMaxAge: 60,
    contentType: "application/json",
  });
  console.log("Active ATL pointer:", res.url);
}

const args = process.argv.slice(2);

if (args[0] === "--rollback") {
  const url = args[1];
  const metaUrl = url.replace(/\.npz$/, ".json");
  const meta = await (await fetch(metaUrl)).json();
  await writeLatest({ ...meta, snapshot_url: url, rolled_back_at_utc: new Date().toISOString() });
  process.exit(0);
}

const dir = args[0] || "out";
const meta = JSON.parse(fs.readFileSync(path.join(dir, "meta.json"), "utf8"));
const name = `atl/snapshot-${meta.snapshot_sha256.slice(0, 16)}`;

let snapshotUrl;
try {
  snapshotUrl = (await head(`${name}.npz`)).url;
  console.log("Snapshot already uploaded:", snapshotUrl);
} catch {
  const res = await put(`${name}.npz`, fs.readFileSync(path.join(dir, "atl_snapshot.npz")), {
    access: "public",
    addRandomSuffix: false,
    contentType: "application/octet-stream",
    multipart: true,
  });
  snapshotUrl = res.url;
  console.log("Uploaded snapshot:", snapshotUrl);
}
const latest = {
  ...meta,
  snapshot_url: snapshotUrl,
  uploaded_at_utc: new Date().toISOString().replace(/\.\d{3}Z$/, "Z"),
};
await put(`${name}.json`, JSON.stringify(latest, null, 2), {
  access: "public", addRandomSuffix: false, allowOverwrite: true, contentType: "application/json",
});
await writeLatest(latest);
