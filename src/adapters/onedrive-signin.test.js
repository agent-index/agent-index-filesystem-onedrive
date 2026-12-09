// 2.9.0 (core 4.3.0 part A §4.5, §4.7): OneDrive's sign-in hooks for the shared
// library's sign-in flow: createSignIn / signInSecrets / clearSignInSecrets /
// exchangeCode / withCredentialLock, the state kept beside the PKCE verifier in
// OneDrive's own files (tmp first, workspace second), and the lock rule (the
// library holds the credential lock around exchangeCode, which never takes it).
import { test } from 'node:test';
import assert from 'node:assert/strict';
import { mkdtemp, readFile, writeFile, rm } from 'node:fs/promises';
import { createHash } from 'node:crypto';
import os from 'node:os';
import path from 'node:path';
import { OneDriveAdapter, CredentialLockBusyError } from './onedrive.js';

async function fixture(conn = { tenant_id: 'T-SI', client_id: 'C-SI' }, tokens = null) {
  const dir = await mkdtemp(path.join(os.tmpdir(), 'od-signin-'));
  if (tokens) await writeFile(path.join(dir, 'onedrive.json'), JSON.stringify(tokens));
  const a = new OneDriveAdapter();
  await a.initialize(conn, dir);
  return { a, dir, cleanup: async () => { a._removeFile = null; await a._clearVerifier(); await rm(dir, { recursive: true, force: true }); } };
}
const qs = (url) => new URL(url).searchParams;
const readJson = async (p) => JSON.parse(await readFile(p, 'utf8'));

test('signInProvider names OneDrive / Microsoft', () => {
  assert.deepEqual(new OneDriveAdapter().signInProvider, { backend: 'onedrive', service: 'OneDrive', account: 'Microsoft' });
});

test('createSignIn: the URL carries state, code_challenge and S256; both PKCE files hold verifier and state', async () => {
  const { a, dir, cleanup } = await fixture();
  try {
    const r = await a.createSignIn({ fresh: true, state: 'STATE-ONE-0123456789' });
    assert.equal(r.state, 'STATE-ONE-0123456789');
    assert.equal(r.code_verifier, undefined, 'the verifier stays in OneDrive\'s files');
    const q = qs(r.auth_url);
    assert.match(r.auth_url, /login\.microsoftonline\.com\/T-SI\/oauth2\/v2\.0\/authorize/);
    assert.equal(q.get('state'), 'STATE-ONE-0123456789');
    assert.equal(q.get('code_challenge_method'), 'S256');
    assert.equal(q.get('redirect_uri'), 'http://localhost:3939/');
    assert.equal(a._pkcePaths().length, 2);
    const tmp = await readJson(a.pkceTmpPath);
    const ws = await readJson(path.join(dir, 'onedrive-pkce.json'));
    for (const f of [tmp, ws]) {
      assert.equal(f.state, 'STATE-ONE-0123456789');
      assert.ok(f.code_verifier && f.code_verifier.length >= 43);
      assert.ok(f.created > 0);
    }
    assert.equal(q.get('code_challenge'), createHash('sha256').update(ws.code_verifier).digest('base64url'));
  } finally { await cleanup(); }
});

test('createSignIn: a non-fresh call within 10 minutes reuses the stored verifier and state; fresh makes a new pair', async () => {
  const { a, cleanup } = await fixture();
  try {
    const r1 = await a.createSignIn({ fresh: true, state: 'S1-aaaaaaaaaaaaaaaa' });
    const r2 = await a.createSignIn({ fresh: false, state: 'S2-bbbbbbbbbbbbbbbb' });
    assert.equal(r2.state, 'S1-aaaaaaaaaaaaaaaa', 'the state actually in the URL is the stored one');
    assert.equal(qs(r2.auth_url).get('code_challenge'), qs(r1.auth_url).get('code_challenge'));
    const r3 = await a.createSignIn({ fresh: true, state: 'S3-cccccccccccccccc' });
    assert.equal(r3.state, 'S3-cccccccccccccccc');
    assert.notEqual(qs(r3.auth_url).get('code_challenge'), qs(r1.auth_url).get('code_challenge'));
  } finally { await cleanup(); }
});

test('createSignIn: an old-format pair without state, or one over 10 minutes old, is not reused', async () => {
  const { a, dir, cleanup } = await fixture();
  try {
    const old = JSON.stringify({ code_verifier: 'old-verifier-'.padEnd(43, 'x'), created: Date.now() });
    await writeFile(a.pkceTmpPath, old); await writeFile(path.join(dir, 'onedrive-pkce.json'), old);
    const r = await a.createSignIn({ fresh: false, state: 'NEW-STATE-dddddddddd' });
    assert.equal(r.state, 'NEW-STATE-dddddddddd');
    assert.notEqual((await readJson(a.pkceTmpPath)).code_verifier, 'old-verifier-'.padEnd(43, 'x'));
    const stale = JSON.stringify({ code_verifier: 'stale-verifier'.padEnd(43, 'y'), state: 'STALE', created: Date.now() - 11 * 60 * 1000 });
    await writeFile(a.pkceTmpPath, stale); await writeFile(path.join(dir, 'onedrive-pkce.json'), stale);
    const r2 = await a.createSignIn({ fresh: false, state: 'NEWER-eeeeeeeeeeeee' });
    assert.equal(r2.state, 'NEWER-eeeeeeeeeeeee');
  } finally { await cleanup(); }
});

test('signInSecrets: the stored pair only when its state equals the record\'s; null for an old-format file or another state', async () => {
  const { a, dir, cleanup } = await fixture();
  try {
    const r = await a.createSignIn({ fresh: true, state: 'MATCH-ffffffffffffff' });
    const s = await a.signInSecrets({ state: r.state });
    assert.equal(s.state, 'MATCH-ffffffffffffff');
    assert.equal(s.code_verifier, (await readJson(a.pkceTmpPath)).code_verifier);
    assert.equal(await a.signInSecrets({ state: 'OTHER-gggggggggggggg' }), null, 'stored state differs from the record');
    assert.equal(await a.signInSecrets({}), null);
    const old = JSON.stringify({ code_verifier: 'v'.repeat(43), created: Date.now() });
    await writeFile(a.pkceTmpPath, old); await writeFile(path.join(dir, 'onedrive-pkce.json'), old);
    assert.equal(await a.signInSecrets({ state: 'MATCH-ffffffffffffff' }), null, 'old format, no state');
  } finally { await cleanup(); }
});

test('signInSecrets: falls back to the workspace copy when the tmp copy names another sign-in', async () => {
  const { a, dir, cleanup } = await fixture();
  try {
    await writeFile(a.pkceTmpPath, JSON.stringify({ code_verifier: 'a'.repeat(43), state: 'TMP-STATE', created: Date.now() }));
    await writeFile(path.join(dir, 'onedrive-pkce.json'), JSON.stringify({ code_verifier: 'b'.repeat(43), state: 'WS-STATE', created: Date.now() }));
    assert.deepEqual(await a.signInSecrets({ state: 'WS-STATE' }), { state: 'WS-STATE', code_verifier: 'b'.repeat(43) });
  } finally { await cleanup(); }
});

test('clearSignInSecrets: no usable verifier or state in either file, also when the mount refuses the delete (finding 116)', async () => {
  for (const refuse of [false, true]) {
    const { a, dir, cleanup } = await fixture();
    try {
      const r = await a.createSignIn({ fresh: true, state: 'CLEAR-hhhhhhhhhhhhhh' });
      if (refuse) a._removeFile = async () => { throw Object.assign(new Error('EPERM'), { code: 'EPERM' }); };
      await a.clearSignInSecrets();
      assert.equal(await a._readVerifier(), null);
      assert.equal(await a.signInSecrets({ state: r.state }), null);
      for (const p of [a.pkceTmpPath, path.join(dir, 'onedrive-pkce.json')]) {
        let v = null; try { v = await readJson(p); } catch { v = null; }
        if (refuse) assert.deepEqual(v, { code_verifier: null, state: null, created: 0 });
        else assert.equal(v, null);
      }
      const again = await a.createSignIn({ fresh: false, state: 'AFTER-iiiiiiiiiiiiii' });
      assert.equal(again.state, 'AFTER-iiiiiiiiiiiiii', 'a cleared pair is never reused');
    } finally { await cleanup(); }
  }
});

test('the /tmp PKCE copy is per install, not per tenant (finding 116)', async () => {
  const x = await fixture({ tenant_id: 'T-SAME', client_id: 'C-SAME' });
  const y = await fixture({ tenant_id: 'T-SAME', client_id: 'C-SAME' });
  try {
    assert.notEqual(x.a.pkceTmpPath, y.a.pkceTmpPath);
    const rx = await x.a.createSignIn({ fresh: true, state: 'X-jjjjjjjjjjjjjjjjj' });
    const ry = await y.a.createSignIn({ fresh: false, state: 'Y-kkkkkkkkkkkkkkkkk' });
    assert.notEqual(qs(rx.auth_url).get('code_challenge'), qs(ry.auth_url).get('code_challenge'));
    assert.equal(ry.state, 'Y-kkkkkkkkkkkkkkkkk');
  } finally { await x.cleanup(); await y.cleanup(); }
});

test('the sign-in link requests the User.Read.All directory-read scope (identityperm)', async () => {
  const { a, cleanup } = await fixture();
  try {
    const scope = qs((await a.createSignIn({ fresh: true, state: 'SCOPE-lllllllllllll' })).auth_url).get('scope') || '';
    assert.match(scope, /\bUser\.Read\.All\b/, 'resolveIdentity needs directory read');
    assert.match(scope, /\bFiles\.ReadWrite\.All\b/);
    assert.match(scope, /\bSites\.ReadWrite\.All\b/);
    assert.match(scope, /\boffline_access\b/);
  } finally { await cleanup(); }
});

test('startAuth / completeAuth are throwing wrappers; no _extractAuthCode remains', async () => {
  const a = new OneDriveAdapter();
  await assert.rejects(() => a.startAuth(), (e) => e.code === 'INVALID_ARGS' && /aifs_authenticate/.test(e.message));
  await assert.rejects(() => a.completeAuth('code'), (e) => e.code === 'INVALID_ARGS' && /aifs_authenticate/.test(e.message));
  assert.equal(typeof a._extractAuthCode, 'undefined');
  const src = await readFile(new URL('./onedrive.js', import.meta.url), 'utf8');
  assert.doesNotMatch(src, /_extractAuthCode/);
});

// ─── exchangeCode ─────────────────────────────────────────────────────

function fakeTokenAndGraph({ meStatus = 200, tokenBody } = {}) {
  const seen = { token: [], graph: [] };
  const fake = async (url, opts = {}) => {
    const u = String(url);
    if (u.includes('/oauth2/v2.0/token')) {
      seen.token.push(new URLSearchParams(opts.body));
      return { ok: true, status: 200, json: async () => tokenBody || { access_token: 'acc-1', refresh_token: 'ref-1', expires_in: 3600 } };
    }
    seen.graph.push(u);
    if (meStatus !== 200) return { ok: false, status: meStatus, statusText: 'Unauthorized', headers: new Map(), json: async () => ({}) };
    return { ok: true, status: 200, headers: new Map(), json: async () => ({ mail: 'Member.Three@Example.com' }) };
  };
  return { fake, seen };
}

test('exchangeCode sends code_verifier and redirect_uri http://localhost:3939/ and saves the store', async () => {
  const { a, dir, cleanup } = await fixture();
  const ms = fakeTokenAndGraph();
  const real = globalThis.fetch; globalThis.fetch = ms.fake;
  try {
    const r = await a.exchangeCode({ code: 'CODE-1', code_verifier: 'VERIFIER-1'.padEnd(43, 'z') });
    assert.deepEqual(r, { user_identity: 'Member.Three@Example.com' });
    const body = ms.seen.token[0];
    assert.equal(body.get('grant_type'), 'authorization_code');
    assert.equal(body.get('code'), 'CODE-1');
    assert.equal(body.get('code_verifier'), 'VERIFIER-1'.padEnd(43, 'z'));
    assert.equal(body.get('redirect_uri'), 'http://localhost:3939/');
    const store = await readJson(path.join(dir, 'onedrive.json'));
    assert.equal(store.access_token, 'acc-1'); assert.equal(store.refresh_token, 'ref-1');
  } finally { globalThis.fetch = real; await cleanup(); }
});

test('exchangeCode run inside _withCredentialLock completes at once (no nested lock, no CredentialLockBusyError)', async () => {
  const { a, dir, cleanup } = await fixture();
  const ms = fakeTokenAndGraph();
  const real = globalThis.fetch; globalThis.fetch = ms.fake;
  try {
    a._credLockTimeoutMs = 2000;
    const t0 = Date.now();
    const r = await a.withCredentialLock(() => a.exchangeCode({ code: 'C', code_verifier: 'v'.repeat(43) }));
    assert.equal(r.user_identity, 'Member.Three@Example.com');
    assert.ok(Date.now() - t0 < 1500, `took ${Date.now() - t0} ms`);
    const lock = await readJson(path.join(dir, 'onedrive.json.lock'));
    assert.equal(lock.released, true);
  } catch (e) {
    assert.ok(!(e instanceof CredentialLockBusyError), 'must not wait on its own lock');
    throw e;
  } finally { globalThis.fetch = real; await cleanup(); }
});

test('exchangeCode: a 401 on /me returns at once with identity unknown (no renewal, no lock wait)', async () => {
  const { a, cleanup } = await fixture();
  const ms = fakeTokenAndGraph({ meStatus: 401 });
  const real = globalThis.fetch; globalThis.fetch = ms.fake;
  try {
    a._credLockTimeoutMs = 3000;
    const t0 = Date.now();
    const r = await a.withCredentialLock(() => a.exchangeCode({ code: 'C', code_verifier: 'v'.repeat(43) }));
    assert.equal(r.user_identity, 'unknown');
    assert.equal(ms.seen.token.length, 1, 'only the exchange, no refresh');
    assert.ok(Date.now() - t0 < 1500, `took ${Date.now() - t0} ms`);
  } finally { globalThis.fetch = real; await cleanup(); }
});

test('exchangeCode: invalid_grant is AUTH_FAILED retryable; a public-client error is not retryable', async () => {
  const { a, cleanup } = await fixture();
  const real = globalThis.fetch;
  try {
    globalThis.fetch = async () => ({ ok: false, status: 400, statusText: 'Bad Request', json: async () => ({ error: 'invalid_grant', error_description: 'AADSTS54005: code already redeemed' }) });
    await assert.rejects(() => a.exchangeCode({ code: 'C', code_verifier: 'v'.repeat(43) }), (e) => e.code === 'AUTH_FAILED' && e.details.retryable === true);
    globalThis.fetch = async () => ({ ok: false, status: 400, statusText: 'Bad Request', json: async () => ({ error: 'invalid_client', error_description: 'AADSTS7000218: client_assertion or client_secret required' }) });
    await assert.rejects(() => a.exchangeCode({ code: 'C', code_verifier: 'v'.repeat(43) }), (e) => e.code === 'AUTH_FAILED' && e.details.retryable === false);
  } finally { globalThis.fetch = real; await cleanup(); }
});

test('no refresh token after the in-lock re-read: getAuthStatus says expired, needs_auth true (not refresh_failed)', async () => {
  // On disk the store has lost its refresh token; this process still holds one in memory.
  const { a, cleanup } = await fixture(undefined, { access_token: 'a1', expires_at: Date.now() - 1000 });
  try {
    a.tokens = { access_token: 'a1', refresh_token: 'r-held', expires_at: Date.now() - 1000 };
    const real = globalThis.fetch; let calls = 0;
    globalThis.fetch = async () => { calls++; return { ok: false, status: 500, json: async () => ({}) }; };
    try {
      const st = await a.getAuthStatus();
      assert.equal(st.reason, 'expired'); assert.equal(st.needs_auth, true);
      assert.equal(calls, 0);
    } finally { globalThis.fetch = real; }
  } finally { await cleanup(); }
});
