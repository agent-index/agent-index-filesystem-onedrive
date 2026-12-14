// 2.9.0 (core 4.3.0 part A §4.5, §4.7): aifs_authenticate and aifs_auth_status through the
// executor, as child processes (`node src/exec.mjs ...`) against a temp install, sandboxed
// (AIFS_SANDBOXED=1, so the paste flow: no listener). Microsoft is stubbed by a module
// loaded with --import that replaces globalThis.fetch and logs each call to a file.
import { test } from 'node:test';
import assert from 'node:assert/strict';
import { spawnSync } from 'node:child_process';
import { mkdtemp, mkdir, writeFile, readFile, rm, chmod } from 'node:fs/promises';
import { existsSync } from 'node:fs';
import { fileURLToPath, pathToFileURL } from 'node:url';
import os from 'node:os';
import path from 'node:path';

const here = path.dirname(fileURLToPath(import.meta.url));
const EXEC = path.join(here, 'exec.mjs');
const IS_ROOT = typeof process.getuid === 'function' && process.getuid() === 0;
// A folder's mode can't make it read-only on Windows (only files honour the read-only attribute).
const NO_FOLDER_MODES = IS_ROOT ? 'root ignores file modes' : (process.platform === 'win32' && 'Windows ignores folder modes');

const STUB = `
import { appendFileSync } from 'node:fs';
const log = process.env.AIFS_TEST_FETCH_LOG;
globalThis.fetch = async (url, opts = {}) => {
  const u = String(url);
  const kind = u.includes('/oauth2/v2.0/token') ? 'token' : 'graph';
  let body = null;
  if (kind === 'token') body = Object.fromEntries(new URLSearchParams(String(opts.body || '')));
  if (log) appendFileSync(log, JSON.stringify({ kind, url: u, body }) + '\\n');
  if (kind === 'token') {
    return { ok: true, status: 200, statusText: 'OK', headers: new Map(),
      json: async () => ({ access_token: 'acc-x', refresh_token: 'ref-x', expires_in: 3600 }) };
  }
  return { ok: true, status: 200, statusText: 'OK', headers: new Map(),
    json: async () => ({ mail: 'member.three@example.com' }) };
};
`;

async function install() {
  const root = await mkdtemp(path.join(os.tmpdir(), 'od-exec-auth-'));
  const tmp = path.join(root, 'tmp');
  await mkdir(tmp, { recursive: true });
  const creds = path.join(root, '.agent-index', 'credentials');
  await mkdir(creds, { recursive: true });
  await writeFile(path.join(root, 'agent-index.json'), JSON.stringify({
    remote_filesystem: {
      backend: 'onedrive',
      connection: { tenant_id: 'T-EXEC', client_id: 'C-EXEC', site_id: 'S', drive_id: 'D' },
      auth: { method: 'per-member', credential_store: '.agent-index/credentials/' },
    },
  }));
  const stub = path.join(root, 'fetch-stub.mjs');
  await writeFile(stub, STUB);
  const fetchLog = path.join(root, 'fetch.log');
  const run = (tool, args) => {
    const argv = ['--no-warnings', '--import', pathToFileURL(stub).href, EXEC, tool];
    if (args !== undefined) argv.push(JSON.stringify(args));
    const r = spawnSync(process.execPath, argv, {
      encoding: 'utf8',
      env: {
        ...process.env,
        AIFS_CONFIG_PATH: path.join(root, 'agent-index.json'),
        AIFS_SANDBOXED: '1',
        AIFS_TEST_FETCH_LOG: fetchLog,
        TMPDIR: tmp, TMP: tmp, TEMP: tmp,
        HTTPS_PROXY: '', https_proxy: '', AIFS_VERBOSE: '',
      },
    });
    let out = null;
    try { out = JSON.parse(r.stdout); } catch { out = { raw: r.stdout, stderr: r.stderr }; }
    return { code: r.status, out, stderr: r.stderr };
  };
  const calls = async () => {
    try { return (await readFile(fetchLog, 'utf8')).trim().split('\n').filter(Boolean).map((l) => JSON.parse(l)); } catch { return []; }
  };
  const record = async () => { try { return JSON.parse(await readFile(path.join(creds, 'pending-auth.json'), 'utf8')); } catch { return null; } };
  // (OneDrive's tmp PKCE copy lives under TMPDIR, i.e. `tmp`.)
  return { root, tmp, creds, run, calls, record, cleanup: () => rm(root, { recursive: true, force: true }) };
}

async function readJsonOrNull(p) { try { return JSON.parse(await readFile(p, 'utf8')); } catch { return null; } }

test('exec: start writes a schema-2 record with state and no code_verifier; a second start returns the same link', async () => {
  const t = await install();
  try {
    const r1 = t.run('aifs_authenticate', { action: 'start' });
    assert.equal(r1.code, 0, r1.stderr);
    assert.equal(r1.out.status, 'awaiting_code');
    assert.equal(r1.out.flow, 'paste');
    assert.match(r1.out.member_message, /whole address/);
    const rec = await t.record();
    assert.equal(rec.schema, 2); assert.equal(rec.backend, 'onedrive'); assert.equal(rec.status, 'pending');
    assert.equal(typeof rec.state, 'string'); assert.ok(rec.state.length >= 43);
    assert.equal(rec.code_verifier, undefined, 'OneDrive keeps its verifier in its own files');
    assert.equal(rec.link, r1.out.auth_url);
    assert.equal(new URL(rec.link).searchParams.get('state'), rec.state);
    const ws = await readJsonOrNull(path.join(t.creds, 'onedrive-pkce.json'));
    assert.equal(ws.state, rec.state);
    const r2 = t.run('aifs_authenticate', { action: 'start' });
    assert.equal(r2.out.auth_url, r1.out.auth_url);
    assert.equal(r2.out.reused, true);
  } finally { await t.cleanup(); }
});

test('exec: a bare code is refused (whole_url_required); nothing exchanged, the record untouched', async () => {
  const t = await install();
  try {
    const none = t.run('aifs_authenticate', { auth_code: '4/0Abc' });
    assert.equal(none.code, 1);
    assert.equal(none.out.error, 'AUTH_FAILED'); assert.equal(none.out.reason, 'whole_url_required');
    assert.equal(none.out.pending_kept, false);
    t.run('aifs_authenticate', { action: 'start' });
    const before = await readFile(path.join(t.creds, 'pending-auth.json'), 'utf8');
    const r = t.run('aifs_authenticate', { action: 'complete', auth_code: '0.AXoAbc-bare-code' });
    assert.equal(r.code, 1);
    assert.equal(r.out.reason, 'whole_url_required'); assert.equal(r.out.pending_kept, true);
    assert.equal(await readFile(path.join(t.creds, 'pending-auth.json'), 'utf8'), before, 'record unchanged');
    assert.equal((await t.calls()).filter((c) => c.kind === 'token').length, 0);
  } finally { await t.cleanup(); }
});

test('exec: a whole address with another state is state_mismatch, pending kept, the token endpoint never called', async () => {
  const t = await install();
  try {
    const s = t.run('aifs_authenticate', { action: 'start' });
    const r = t.run('aifs_authenticate', { action: 'complete', auth_code: 'http://localhost:3939/?code=CODE-1&state=not-the-state' });
    assert.equal(r.code, 1);
    assert.equal(r.out.error, 'AUTH_FAILED'); assert.equal(r.out.reason, 'state_mismatch');
    assert.equal(r.out.pending_kept, true); assert.equal(r.out.auth_url, s.out.auth_url);
    assert.equal((await t.calls()).filter((c) => c.kind === 'token').length, 0);
  } finally { await t.cleanup(); }
});

test('exec: the whole address with the right state completes, writes identity.json and clears the PKCE pair', async () => {
  const t = await install();
  try {
    t.run('aifs_authenticate', { action: 'start' });
    const rec = await t.record();
    const ws = await readJsonOrNull(path.join(t.creds, 'onedrive-pkce.json'));
    const r = t.run('aifs_authenticate', { auth_code: `localhost:3939/?code=CODE-OK&state=${encodeURIComponent(rec.state)}` });
    assert.equal(r.code, 0, JSON.stringify(r.out));
    assert.equal(r.out.status, 'authenticated');
    assert.equal(r.out.user_identity, 'member.three@example.com');
    assert.match(r.out.member_message, /signed in to OneDrive as member\.three@example\.com/);
    const tokenCalls = (await t.calls()).filter((c) => c.kind === 'token');
    assert.equal(tokenCalls.length, 1);
    assert.equal(tokenCalls[0].body.code, 'CODE-OK');
    assert.equal(tokenCalls[0].body.code_verifier, ws.code_verifier);
    assert.equal(tokenCalls[0].body.redirect_uri, 'http://localhost:3939/');
    assert.equal((await readJsonOrNull(path.join(t.creds, 'identity.json'))).email, 'member.three@example.com');
    assert.equal((await readJsonOrNull(path.join(t.creds, 'onedrive.json'))).refresh_token, 'ref-x');
    const after = await readJsonOrNull(path.join(t.creds, 'onedrive-pkce.json'));
    assert.ok(!after || !after.code_verifier, 'the used pair is gone');
    const pend = await t.record();
    assert.ok(!pend || pend.status !== 'pending', 'no sign-in left waiting');
    // The status now reads the saved credential.
    const st = t.run('aifs_auth_status');
    assert.equal(st.out.authenticated, true);
  } finally { await t.cleanup(); }
});

test('exec: aifs_auth_status with no credential says needs_auth true and bootstrap needs_auth', async () => {
  const t = await install();
  try {
    const st = t.run('aifs_auth_status');
    assert.equal(st.code, 0);
    assert.equal(st.out.authenticated, false); assert.equal(st.out.reason, 'no_credential'); assert.equal(st.out.needs_auth, true);
    assert.equal(st.out.bootstrap, 'needs_auth');
  } finally { await t.cleanup(); }
});

test('exec: a read-only credential folder at start is pending_not_saved (M18) and leaves no PKCE pair in either file', { skip: NO_FOLDER_MODES }, async () => {
  const t = await install();
  try {
    await chmod(t.creds, 0o555);
    const r = t.run('aifs_authenticate', { action: 'start' });
    assert.equal(r.code, 1);
    assert.equal(r.out.error, 'AUTH_FAILED'); assert.equal(r.out.reason, 'pending_not_saved');
    assert.match(r.out.member_message, /couldn't start the sign-in because I couldn't save it/);
    assert.equal(existsSync(path.join(t.creds, 'onedrive-pkce.json')), false);
    const { readdir } = await import('node:fs/promises');
    for (const f of (await readdir(t.tmp)).filter((n) => n.startsWith('aifs-onedrive-pkce-'))) {
      const v = await readJsonOrNull(path.join(t.tmp, f));
      assert.ok(!v || !v.code_verifier, `no usable pair left in ${f}`);
    }
  } finally { await chmod(t.creds, 0o755).catch(() => {}); await t.cleanup(); }
});
