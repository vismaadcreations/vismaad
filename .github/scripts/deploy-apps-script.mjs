// Deploys the files in apps-script/ to the Vismaad Creations Apps Script project and moves the EXISTING web-app
// deployment to the new version, so the app's /exec link never changes. Run by .github/workflows/deploy-apps-script.yml.
// Files that exist only in Apps Script are kept. Nothing is uploaded when nothing changed (unless GAS_FORCE=true).
// Settings (environment): GAS_REFRESH_TOKEN (GitHub secret), GAS_CLIENT_ID, GAS_CLIENT_SECRET, GAS_SCRIPT_ID,
// GAS_DEPLOYMENT_ID, optional GAS_FORCE, GAS_DESCRIPTION.
import { readdirSync, readFileSync, statSync } from 'node:fs';
import { join, extname, basename } from 'node:path';
import vm from 'node:vm';

const API = 'https://script.googleapis.com/v1/projects/';
const TYPES = { '.gs': 'SERVER_JS', '.html': 'HTML' };
const REQUIRED = ['GAS_REFRESH_TOKEN', 'GAS_CLIENT_ID', 'GAS_CLIENT_SECRET', 'GAS_SCRIPT_ID', 'GAS_DEPLOYMENT_ID'];

export function readLocalFiles(dir) {
  const out = [];
  for (const f of readdirSync(dir).sort()) {
    if (f.startsWith('.') || !statSync(join(dir, f)).isFile()) continue;
    const ext = extname(f);
    let type = TYPES[ext];
    if (f === 'appsscript.json') type = 'JSON';
    if (!type) continue;
    out.push({ name: basename(f, ext), type, source: readFileSync(join(dir, f), 'utf8') });
  }
  return out;
}

export function checkFiles(files) {
  const code = files.find(f => f.name === 'Code' && f.type === 'SERVER_JS');
  if (!code) throw new Error('Code.gs is missing from apps-script/');
  if (!/function\s+doGet\s*\(/.test(code.source) || !/function\s+doPost\s*\(/.test(code.source))
    throw new Error('Code.gs has no doGet/doPost, so the web app would stop working');
  for (const f of files) {
    if (!f.source.trim()) throw new Error(f.name + ' is empty');
    if (f.type === 'SERVER_JS') {
      try { new vm.Script(f.source, { filename: f.name + '.gs' }); }
      catch (e) { throw new Error(f.name + '.gs has a code error: ' + e.message); }
    }
    if (f.type === 'JSON') {
      let m;
      try { m = JSON.parse(f.source); } catch (e) { throw new Error('appsscript.json is not valid: ' + e.message); }
      if (!m.webapp) throw new Error('appsscript.json has no webapp section, so the web app would stop working');
    }
  }
}

const norm = (s) => String(s).replace(/\r\n/g, '\n').replace(/\s+$/, '');

export function mergeFiles(remote, local) {
  const byName = new Map(local.map(f => [f.name, f]));
  let changed = false;
  const files = remote.map(r => {
    const l = byName.get(r.name);
    if (!l) return { name: r.name, type: r.type, source: r.source };
    byName.delete(r.name);
    if (l.type !== r.type || norm(l.source) !== norm(r.source)) changed = true;
    return { name: l.name, type: l.type, source: l.source };
  });
  for (const l of byName.values()) { files.push({ name: l.name, type: l.type, source: l.source }); changed = true; }
  files.sort((a, b) => (a.name === 'appsscript' ? -1 : b.name === 'appsscript' ? 1 : 0));
  return { files, changed };
}

async function call(fetch, what, url, opt) {
  const res = await fetch(url, opt);
  if (!res.ok) {
    let msg = '';
    try { const j = await res.json(); msg = (j.error && (j.error.message || j.error_description || j.error)) || ''; } catch (_) {}
    throw new Error(what + ' failed (HTTP ' + res.status + ')' + (msg ? ': ' + String(msg).slice(0, 300) : ''));
  }
  return res.json();
}

export async function deploy({ env = process.env, local, fetch = globalThis.fetch, log = console.log, description } = {}) {
  const missing = REQUIRED.filter(k => !env[k]);
  if (missing.length) throw new Error('Missing setting: ' + missing.join(', '));
  checkFiles(local);
  const sid = encodeURIComponent(env.GAS_SCRIPT_ID), dep = encodeURIComponent(env.GAS_DEPLOYMENT_ID);

  const body = new URLSearchParams({ client_id: env.GAS_CLIENT_ID, client_secret: env.GAS_CLIENT_SECRET, refresh_token: env.GAS_REFRESH_TOKEN, grant_type: 'refresh_token' });
  let tok;
  try { tok = await call(fetch, 'Google sign-in', 'https://oauth2.googleapis.com/token', { method: 'POST', body }); }
  catch (e) { throw new Error(e.message + ' — the saved Google login may have expired or been removed; sign in again and update the GAS_REFRESH_TOKEN secret'); }
  const headers = { Authorization: 'Bearer ' + tok.access_token, 'Content-Type': 'application/json' };
  log('Signed in to Google.');

  const cur = await call(fetch, 'Reading the Apps Script project', API + sid + '/content', { headers });
  const { files, changed } = mergeFiles(cur.files || [], local);
  if (!changed && env.GAS_FORCE !== 'true') { log('Apps Script already has these files. Nothing to deploy.'); return { skipped: true }; }

  await call(fetch, 'Upload of the files', API + sid + '/content', { method: 'PUT', headers, body: JSON.stringify({ files }) });
  log('Uploaded: ' + files.map(f => f.name).join(', '));
  const desc = String(description || env.GAS_DESCRIPTION || 'Auto deploy').slice(0, 100);
  const ver = await call(fetch, 'Making a new version', API + sid + '/versions', { method: 'POST', headers, body: JSON.stringify({ description: desc }) });
  log('New version ' + ver.versionNumber + '.');
  await call(fetch, 'Updating the deployment', API + sid + '/deployments/' + dep, { method: 'PUT', headers,
    body: JSON.stringify({ deploymentConfig: { scriptId: env.GAS_SCRIPT_ID, versionNumber: ver.versionNumber, manifestFileName: 'appsscript', description: desc } }) });
  const now = await call(fetch, 'Checking the deployment', API + sid + '/deployments/' + dep, { headers });
  if (!now.deploymentConfig || now.deploymentConfig.versionNumber !== ver.versionNumber)
    throw new Error('Checking the deployment failed: it is on version ' + (now.deploymentConfig && now.deploymentConfig.versionNumber) + ', expected ' + ver.versionNumber);
  log('Live: the web app link now runs version ' + ver.versionNumber + ' (same link as before).');
  return { versionNumber: ver.versionNumber };
}

if (import.meta.url === 'file://' + process.argv[1]) {
  const dir = process.argv[2] || 'apps-script';
  deploy({ local: readLocalFiles(dir) }).catch(e => { console.error('DEPLOY FAILED: ' + e.message); process.exit(1); });
}
