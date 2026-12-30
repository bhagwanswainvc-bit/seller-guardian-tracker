// Proxies dashboard calls to the Google Apps Script API, adding the secret token server-side.
// Env vars (Vercel project settings): GS_SCRIPT_URL = Apps Script web app /exec URL, GS_API_TOKEN = same as API_TOKEN in Script Properties.

const ALLOWED = new Set([
  'getData',
  'getIncidentDetails',
  'getSellerDownload',
  'scanBlock',
  'getRowsChunk',
  'getVisits',
  'getDataFreshness',
  'startAutoRefresh',
  'refreshVisitsNow',
]);
const MAX_BODY = 1_000_000;

async function readBody(req) {
  if (req.body && typeof req.body === 'object') return req.body;
  const raw = typeof req.body === 'string' ? req.body : await new Promise((resolve, reject) => {
    let data = '';
    req.on('data', (c) => {
      data += c;
      if (data.length > MAX_BODY) reject(new Error('too large'));
    });
    req.on('end', () => resolve(data));
    req.on('error', reject);
  });
  if (raw.length > MAX_BODY) throw new Error('too large');
  return JSON.parse(raw || '{}');
}

function send(res, status, obj) {
  res.statusCode = status;
  res.setHeader('Content-Type', 'application/json');
  res.setHeader('Cache-Control', 'no-store');
  res.end(JSON.stringify(obj));
}

module.exports = async function handler(req, res) {
  if (req.method !== 'POST') {
    res.setHeader('Allow', 'POST');
    return send(res, 405, { error: 'Method not allowed' });
  }

  const scriptUrl = process.env.GS_SCRIPT_URL;
  const token = process.env.GS_API_TOKEN;
  if (!scriptUrl || !token) return send(res, 503, { error: 'Live sheet is not configured' });
  if (!/^https:\/\/script\.google\.com\/(a\/macros\/[\w.-]+|macros)\/s\/[\w-]+\/exec$/.test(scriptUrl)) {
    return send(res, 503, { error: 'GS_SCRIPT_URL must be the Apps Script web app /exec URL' });
  }

  let body;
  try {
    body = await readBody(req);
  } catch {
    return send(res, 400, { error: 'Invalid request body' });
  }
  const fn = typeof body.fn === 'string' ? body.fn : '';
  if (!ALLOWED.has(fn)) return send(res, 400, { error: 'Unknown function' });
  const args = Array.isArray(body.args) ? body.args : [];

  let upstream;
  try {
    upstream = await fetch(scriptUrl, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ token, fn, args }),
      redirect: 'follow',
    });
  } catch {
    return send(res, 502, { error: 'Could not reach the Apps Script' });
  }

  const text = await upstream.text();
  let json;
  try {
    json = JSON.parse(text);
  } catch {
    return send(res, 502, {
      error: 'Apps Script did not return data. Check that its deployment access is set to "Anyone".',
    });
  }
  if (json && json.error) {
    return send(res, json.error === 'unauthorized' ? 502 : 500, { error: json.error });
  }
  return send(res, 200, json);
};
