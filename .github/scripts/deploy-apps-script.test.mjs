// Tests for deploy-apps-script.mjs. Run: node --test .github/scripts/
import test from 'node:test';
import assert from 'node:assert/strict';
import { mkdtempSync, writeFileSync, mkdirSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { readLocalFiles, mergeFiles, checkFiles, deploy } from './deploy-apps-script.mjs';

const CODE = 'function doGet(e){}\nfunction doPost(e){}\n';
const MANIFEST = '{"timeZone":"Asia/Kolkata","runtimeVersion":"V8","webapp":{"executeAs":"USER_DEPLOYING","access":"ANYONE_ANONYMOUS"}}';

function dir(files) {
  const d = mkdtempSync(join(tmpdir(), 'gas-'));
  for (const [n, s] of Object.entries(files)) writeFileSync(join(d, n), s);
  return d;
}

// ---- readLocalFiles ----
test('reads .gs as SERVER_JS, .html as HTML, appsscript.json as JSON', () => {
  const files = readLocalFiles(dir({ 'Code.gs': CODE, 'Page.html': '<p>x</p>', 'appsscript.json': MANIFEST }));
  const byName = Object.fromEntries(files.map(f => [f.name, f.type]));
  assert.deepEqual(byName, { Code: 'SERVER_JS', Page: 'HTML', appsscript: 'JSON' });
});
test('ignores other files (README, .js tests, hidden files, folders)', () => {
  const d = dir({ 'Code.gs': CODE, 'README.md': '#', 'x.test.mjs': '', '.DS_Store': '', 'other.json': '{}' });
  mkdirSync(join(d, 'sub'));
  assert.deepEqual(readLocalFiles(d).map(f => f.name), ['Code']);
});

// ---- checkFiles (safety before anything is sent) ----
test('refuses when Code is missing', () => {
  assert.throws(() => checkFiles([{ name: 'X', type: 'SERVER_JS', source: 'a' }]), /Code/);
});
test('refuses when Code has no doGet or doPost', () => {
  assert.throws(() => checkFiles([{ name: 'Code', type: 'SERVER_JS', source: 'function a(){}' }]), /doGet/);
});
test('refuses an empty file', () => {
  assert.throws(() => checkFiles([{ name: 'Code', type: 'SERVER_JS', source: CODE }, { name: 'B', type: 'SERVER_JS', source: '  \n' }]), /empty/);
});
test('refuses a script with a syntax error', () => {
  assert.throws(() => checkFiles([{ name: 'Code', type: 'SERVER_JS', source: CODE + 'function (' }]), /Code/);
});
test('refuses a broken manifest or one that is not a web app', () => {
  assert.throws(() => checkFiles([{ name: 'Code', type: 'SERVER_JS', source: CODE }, { name: 'appsscript', type: 'JSON', source: '{bad' }]), /appsscript/);
  assert.throws(() => checkFiles([{ name: 'Code', type: 'SERVER_JS', source: CODE }, { name: 'appsscript', type: 'JSON', source: '{}' }]), /webapp/);
});
test('accepts good files', () => {
  assert.doesNotThrow(() => checkFiles([{ name: 'Code', type: 'SERVER_JS', source: CODE }, { name: 'appsscript', type: 'JSON', source: MANIFEST }]));
});

// ---- mergeFiles: files that live only in Apps Script are kept ----
test('replaces files with the same name and keeps the others', () => {
  const remote = [{ name: 'appsscript', type: 'JSON', source: MANIFEST }, { name: 'Code', type: 'SERVER_JS', source: 'old' }, { name: 'Extra', type: 'SERVER_JS', source: 'keep me' }];
  const { files, changed } = mergeFiles(remote, [{ name: 'Code', type: 'SERVER_JS', source: CODE }]);
  assert.equal(changed, true);
  assert.deepEqual(files.map(f => [f.name, f.source]), [['appsscript', MANIFEST], ['Code', CODE], ['Extra', 'keep me']]);
});
test('adds a new file and keeps the manifest first', () => {
  const { files } = mergeFiles([{ name: 'Code', type: 'SERVER_JS', source: CODE }, { name: 'appsscript', type: 'JSON', source: MANIFEST }], [{ name: 'New', type: 'SERVER_JS', source: 'x' }]);
  assert.deepEqual(files.map(f => f.name), ['appsscript', 'Code', 'New']);
});
test('reports no change when sources match (line endings ignored)', () => {
  const { changed } = mergeFiles([{ name: 'Code', type: 'SERVER_JS', source: 'a\r\nb' }], [{ name: 'Code', type: 'SERVER_JS', source: 'a\nb\n' }]);
  assert.equal(changed, false);
});
test('only name, type and source are sent (no remote extras like functionSet)', () => {
  const { files } = mergeFiles([{ name: 'Code', type: 'SERVER_JS', source: 'old', functionSet: {}, createTime: 'x' }], []);
  assert.deepEqual(Object.keys(files[0]).sort(), ['name', 'source', 'type']);
});

// ---- deploy: the full flow against a fake Google ----
function fakeGoogle({ deployedVersion = 15, remote, failAt } = {}) {
  const calls = [];
  remote = remote || [{ name: 'appsscript', type: 'JSON', source: MANIFEST }, { name: 'Code', type: 'SERVER_JS', source: 'old' }, { name: 'NightPrint', type: 'SERVER_JS', source: 'np' }];
  let version = deployedVersion;
  const fetch = async (url, opt = {}) => {
    const method = opt.method || 'GET';
    const body = opt.body && !(opt.body instanceof URLSearchParams) ? JSON.parse(opt.body) : opt.body;
    calls.push({ method, url, body, auth: opt.headers && opt.headers.Authorization });
    const ok = (j) => ({ ok: true, status: 200, json: async () => j, text: async () => JSON.stringify(j) });
    const bad = (s, m) => ({ ok: false, status: s, json: async () => ({ error: { message: m } }), text: async () => m });
    if (failAt && url.includes(failAt.path) && method === failAt.method) return bad(failAt.status || 500, 'boom');
    if (url.startsWith('https://oauth2.googleapis.com/token')) return ok({ access_token: 'AT' });
    if (url.endsWith('/content') && method === 'GET') return ok({ files: remote });
    if (url.endsWith('/content') && method === 'PUT') { remote = body.files; return ok(body); }
    if (url.endsWith('/versions') && method === 'POST') { return ok({ versionNumber: 16 }); }
    if (url.includes('/deployments/DEP') && method === 'PUT') { version = body.deploymentConfig.versionNumber; return ok({ deploymentId: 'DEP' }); }
    if (url.includes('/deployments/DEP') && method === 'GET') return ok({ deploymentId: 'DEP', deploymentConfig: { versionNumber: version } });
    return bad(404, 'not found ' + method + ' ' + url);
  };
  return { fetch, calls, get remote() { return remote; } };
}
const ENV = { GAS_REFRESH_TOKEN: 'RT', GAS_CLIENT_ID: 'CID', GAS_CLIENT_SECRET: 'CS', GAS_SCRIPT_ID: 'SID', GAS_DEPLOYMENT_ID: 'DEP' };
const LOCAL = [{ name: 'Code', type: 'SERVER_JS', source: CODE }];
const quiet = () => {};

test('full deploy: uploads, makes a version, points the SAME deployment at it', async () => {
  const g = fakeGoogle();
  const r = await deploy({ env: ENV, local: LOCAL, fetch: g.fetch, log: quiet, description: 'abc123' });
  assert.equal(r.versionNumber, 16);
  const steps = g.calls.map(c => c.method + ' ' + c.url.replace(/^https:\/\/[^/]+/, '').split('?')[0]);
  assert.deepEqual(steps, ['POST /token', 'GET /v1/projects/SID/content', 'PUT /v1/projects/SID/content', 'POST /v1/projects/SID/versions', 'PUT /v1/projects/SID/deployments/DEP', 'GET /v1/projects/SID/deployments/DEP']);
  const put = g.calls.find(c => c.url.includes('/deployments/DEP') && c.method === 'PUT');
  assert.deepEqual(put.body.deploymentConfig, { scriptId: 'SID', versionNumber: 16, manifestFileName: 'appsscript', description: 'abc123' });
  assert.ok(g.calls.slice(1).every(c => c.auth === 'Bearer AT'));
  assert.deepEqual(g.remote.map(f => f.name), ['appsscript', 'Code', 'NightPrint']); // NightPrint kept
});
test('nothing changed: no upload, no new version, deployment untouched', async () => {
  const g = fakeGoogle({ remote: [{ name: 'appsscript', type: 'JSON', source: MANIFEST }, { name: 'Code', type: 'SERVER_JS', source: CODE }] });
  const r = await deploy({ env: ENV, local: LOCAL, fetch: g.fetch, log: quiet });
  assert.equal(r.skipped, true);
  assert.ok(!g.calls.some(c => c.method === 'PUT' || c.url.endsWith('/versions')));
});
test('FORCE redeploys even when code is unchanged', async () => {
  const g = fakeGoogle({ remote: [{ name: 'Code', type: 'SERVER_JS', source: CODE }] });
  const r = await deploy({ env: { ...ENV, GAS_FORCE: 'true' }, local: LOCAL, fetch: g.fetch, log: quiet });
  assert.equal(r.versionNumber, 16);
});
test('missing setting stops before any network call', async () => {
  for (const k of Object.keys(ENV)) {
    const g = fakeGoogle();
    const env = { ...ENV }; delete env[k];
    await assert.rejects(deploy({ env, local: LOCAL, fetch: g.fetch, log: quiet }), new RegExp(k));
    assert.equal(g.calls.length, 0);
  }
});
test('bad files stop before any network call', async () => {
  const g = fakeGoogle();
  await assert.rejects(deploy({ env: ENV, local: [{ name: 'Code', type: 'SERVER_JS', source: 'nope(' }], fetch: g.fetch, log: quiet }));
  assert.equal(g.calls.length, 0);
});
test('Google refusing the login gives a plain message and stops', async () => {
  const g = fakeGoogle({ failAt: { path: '/token', method: 'POST', status: 400 } });
  await assert.rejects(deploy({ env: ENV, local: LOCAL, fetch: g.fetch, log: quiet }), /sign-in|login/i);
  assert.equal(g.calls.length, 1);
});
test('upload failure stops before a version is made (live app untouched)', async () => {
  const g = fakeGoogle({ failAt: { path: '/content', method: 'PUT' } });
  await assert.rejects(deploy({ env: ENV, local: LOCAL, fetch: g.fetch, log: quiet }), /upload/i);
  assert.ok(!g.calls.some(c => c.url.endsWith('/versions')));
});
test('deployment update failure is reported', async () => {
  const g = fakeGoogle({ failAt: { path: '/deployments/DEP', method: 'PUT' } });
  await assert.rejects(deploy({ env: ENV, local: LOCAL, fetch: g.fetch, log: quiet }), /deployment/i);
});
test('the token never appears in logs, even on errors', async () => {
  const lines = [];
  const g = fakeGoogle({ failAt: { path: '/versions', method: 'POST' } });
  await assert.rejects(deploy({ env: ENV, local: LOCAL, fetch: g.fetch, log: (s) => lines.push(String(s)) }));
  const g2 = fakeGoogle();
  await deploy({ env: ENV, local: LOCAL, fetch: g2.fetch, log: (s) => lines.push(String(s)) });
  assert.ok(lines.length > 0);
  assert.ok(lines.every(l => !l.includes('RT') && !l.includes('AT') && !l.includes('CS')), lines.join('\n'));
});
test('real repo files pass the safety check', () => {
  const files = readLocalFiles(new URL('../../apps-script/', import.meta.url).pathname);
  assert.ok(files.find(f => f.name === 'Code'));
  assert.doesNotThrow(() => checkFiles(files));
});
