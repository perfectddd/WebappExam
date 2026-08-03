// The deployment URL is public configuration, not a credential. Keep it pinned
// here so a stale Vercel environment variable cannot route login to old code.
const GOOGLE_APPS_SCRIPT_URL = 'https://script.google.com/macros/s/AKfycbxP1Qyrp3i_6C2ug5IvXw0w3fnu4_g0KoyU0caZWg7eqTJmzaJYF89D1NdFnhqq6kForw/exec';
const DISABLED_ACTIONS = new Set([
  'getExamSets',
  'getExamSetQuestions',
  'createExamSet',
  'publishExamSet',
  'importQuestionFile',
  'getImportJobs',
  'approveImportJob'
]);

function isDisabledFeatureRequest(body) {
  if (!body || typeof body !== 'object') return false;
  return DISABLED_ACTIONS.has(body.action) ||
    (body.action === 'submitQuiz' && String(body.subjectCode || '').trim().startsWith('SET:'));
}

export default async function handler(req, res) {
  if (req.method !== 'POST') {
    res.setHeader('Allow', 'POST');
    return res.status(405).json({ success: false, message: 'รองรับเฉพาะ POST API' });
  }

  try {
    const body = typeof req.body === 'string' ? JSON.parse(req.body || '{}') : (req.body || {});
    if (isDisabledFeatureRequest(body)) {
      return res.status(410).json({
        success: false,
        code: 'FEATURE_DISABLED',
        message: 'ระบบนำเข้าข้อสอบและชุดข้อสอบแข่งขันถูกปิดใช้งาน'
      });
    }
    const payload = JSON.stringify(body);
    const upstream = await requestAppsScript(GOOGLE_APPS_SCRIPT_URL, 'POST', payload);
    const text = upstream.body;
    const contentType = upstream.contentType;
    if (!contentType.includes('json')) {
      return res.status(502).json({ success: false, message: 'Apps Script ไม่ส่ง JSON กลับมา กรุณาตรวจสอบ deployment' });
    }
    res.setHeader('Cache-Control', 'no-store');
    res.setHeader('Content-Type', 'application/json; charset=utf-8');
    return res.status(upstream.status >= 200 && upstream.status < 300 ? 200 : 502).send(text);
  } catch (error) {
    console.error('Apps Script proxy failed:', error);
    return res.status(502).json({ success: false, message: 'เชื่อมต่อ Apps Script ไม่สำเร็จ', code: 'UPSTREAM_FETCH_FAILED' });
  }
}

function requestAppsScript(url, method, body, redirects = 0, requestHeaders = null) {
  return new Promise((resolve, reject) => {
    const headers = requestHeaders || (method === 'POST' ? {
      'Content-Type': 'text/plain; charset=utf-8',
      Accept: 'application/json',
      'Content-Length': Buffer.byteLength(body)
    } : { Accept: 'application/json' });
    const request = https.request(url, {
      method,
      headers
    }, response => {
      if (response.statusCode >= 300 && response.statusCode < 400 && response.headers.location && redirects < 3) {
        response.resume();
        requestAppsScript(response.headers.location, 'GET', '', redirects + 1, {
          Accept: 'application/json',
          'Content-Length': '0'
        }).then(resolve, reject);
        return;
      }
      let data = '';
      response.setEncoding('utf8');
      response.on('data', chunk => { data += chunk; });
      response.on('end', () => resolve({ status: response.statusCode || 500, contentType: response.headers['content-type'] || '', body: data }));
    });
    request.setTimeout(20000, () => request.destroy(new Error('Apps Script request timed out')));
    request.on('error', reject);
    if (method === 'POST') request.write(body);
    request.end();
  });
}
import https from 'node:https';
