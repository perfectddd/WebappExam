const assert = require('node:assert/strict');
const fs = require('node:fs');
const vm = require('node:vm');

let source = fs.readFileSync('api/quiz.js', 'utf8');
source = source
  .replace("import https from 'node:https';", 'const https = globalThis.__https;')
  .replace('export default async function handler', 'async function handler')
  .concat('\nglobalThis.__requestAppsScript = requestAppsScript;');

const calls = [];
const responses = [
  { statusCode: 302, headers: { location: 'https://example.test/redirected' }, body: '' },
  { statusCode: 200, headers: { 'content-type': 'application/json' }, body: '{"success":true}' }
];
const context = { Buffer };
context.__https = {
  request(url, options, callback) {
    const call = { url, options, writes: [] };
    calls.push(call);
    return {
      setTimeout() {},
      on() {},
      write(value) { call.writes.push(value); },
      end() {
        const next = responses.shift();
        const listeners = {};
        const response = {
          statusCode: next.statusCode,
          headers: next.headers,
          resume() {},
          setEncoding() {},
          on(event, listener) { listeners[event] = listener; return this; }
        };
        callback(response);
        if (next.statusCode === 200) {
          if (next.body) listeners.data(next.body);
          listeners.end();
        }
      }
    };
  }
};
vm.createContext(context);
vm.runInContext(source, context, { filename: 'api/quiz.js' });

(async () => {
  const payload = '{"action":"login","studentId":"1001"}';
  const result = await context.__requestAppsScript('https://example.test/original', 'POST', payload);

  assert.equal(result.status, 200);
  assert.equal(calls.length, 2);
  assert.equal(calls[0].options.method, 'POST');
  assert.equal(calls[1].options.method, 'GET');
  assert.deepEqual(JSON.parse(JSON.stringify(calls[1].options.headers)), {
    Accept: 'application/json',
    'Content-Length': '0'
  });
  assert.deepEqual(calls[1].writes, []);
  console.log('Apps Script redirect GET tests passed');
})().catch(error => {
  console.error(error);
  process.exitCode = 1;
});
