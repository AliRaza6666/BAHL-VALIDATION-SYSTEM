// Vercel Function (Node.js): POST /api/atl/upload-token
//
// Issues short-lived client tokens so the browser can upload the FBR ATL workbook (~170 MB)
// straight to Vercel Blob with upload() from '@vercel/blob/client'. Vercel functions cannot
// receive request bodies over 4.5 MB, so the workbook never passes through the API. After the
// upload the page calls POST /api/atl/build (Python) with the blob URL.
//
// Needs BLOB_READ_WRITE_TOKEN, which Vercel sets when a Blob store is connected to the project.
// No auth check, by decision: the ATL list is public FBR data.
import { handleUpload } from '@vercel/blob/client';

const XLSX_TYPE = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
const MAX_BYTES = 300 * 1024 * 1024;
const UPLOAD_PATH = /^atl\/uploads\/[^/]+\.xlsx$/i;

export default async function handler(req, res) {
  if (req.method !== 'POST') {
    res.setHeader('Allow', 'POST');
    return res.status(405).json({ error: 'Method not allowed' });
  }
  try {
    const body = typeof req.body === 'string' ? JSON.parse(req.body) : req.body;
    const jsonResponse = await handleUpload({
      body,
      request: req,
      onBeforeGenerateToken: async (pathname) => {
        if (!UPLOAD_PATH.test(pathname)) {
          throw new Error('Only an .xlsx workbook under atl/uploads/ can be uploaded');
        }
        return {
          allowedContentTypes: [XLSX_TYPE, 'application/octet-stream'],
          maximumSizeInBytes: MAX_BYTES,
          addRandomSuffix: true,
        };
      },
    });
    return res.status(200).json(jsonResponse);
  } catch (error) {
    return res.status(400).json({ error: error instanceof Error ? error.message : String(error) });
  }
}
