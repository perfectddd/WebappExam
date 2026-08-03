const assert = require('node:assert/strict');
const fs = require('node:fs');
const vm = require('node:vm');

let source = fs.readFileSync('api/quiz.js', 'utf8');
source = source
  .replace("import https from 'node:https';", 'const https = { request: () => { throw new Error(\'upstream must not be called\'); } };')
  .replace('export default async function handler', 'async function handler')
  .concat('\nglobalThis.__handler = handler;');

const context = {};
vm.createContext(context);
vm.runInContext(source, context, { filename: 'api/quiz.js' });

async function request(body) {
  const response = {
    statusCode: null,
    payload: null,
    setHeader() { return this; },
    status(code) { this.statusCode = code; return this; },
    json(payload) { this.payload = payload; return this; },
    send(payload) { this.payload = payload; return this; }
  };
  await context.__handler({ method: 'POST', body }, response);
  return response;
}

(async () => {
  for (const body of [
    { action: 'importQuestionFile' },
    { action: 'getExamSets' },
    { action: 'submitQuiz', subjectCode: 'SET:ARCHIVED' }
  ]) {
    const response = await request(body);
    assert.equal(response.statusCode, 410);
    assert.deepEqual(JSON.parse(JSON.stringify(response.payload)), {
      success: false,
      code: 'FEATURE_DISABLED',
      message: 'ระบบนำเข้าข้อสอบและชุดข้อสอบแข่งขันถูกปิดใช้งาน'
    });
  }
  console.log('Disabled proxy feature contract tests passed');
})().catch(error => {
  console.error(error);
  process.exitCode = 1;
});
