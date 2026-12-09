// 2.9.0 (core 4.3.0 part E §4.1-§4.4, §4.8): OneDrive write safety, refused creates and the
// base64 read, against a stub drive (adapter._graph and globalThis.fetch stubbed): a guarded
// write to a deleted file is a conflict; rewrites carry the tag of this call's own upload and
// never overwrite another save; a head that moved is settled from the versions list; upload
// sessions re-check the cTag before the last chunk and (guarded) are checked after commit
// (decision 44 option c); a refused create is ACCESS_DENIED with action "create".
import { test } from 'node:test';
import assert from 'node:assert/strict';
import { spawnSync } from 'node:child_process';
import { mkdtemp, mkdir, writeFile, rm } from 'node:fs/promises';
import { fileURLToPath, pathToFileURL } from 'node:url';
import os from 'node:os';
import path from 'node:path';
import { OneDriveAdapter } from './onedrive.js';

const CONN = { tenant_id: 't', client_id: 'c', site_id: 'S', drive_id: 'D' };
const BASE = '/sites/S/drives/D';
const MB = 1024 * 1024;
const MARK = '\n<!-- AIFS:FILE-END -->\n';

function graphError(status, code = 'error', message = `Graph ${status}`) {
  const e = new Error(message); e.status = status; e.body = { error: { code, message } }; return e;
}

/**
 * A stub OneDrive library. Items by logical path; every content change is a new version
 * (newest last in `versions`; Graph's list is served newest first). Hooks let a test
 * inject another writer at a chosen moment.
 */
function stubDrive(a, { folders = ['/shared'], hooks = {}, versionsFail = false, tick = 1000 } = {}) {
  const items = new Map();
  const calls = [];
  let n = 0;
  const t0 = Date.parse('2026-12-01T10:00:00Z');
  const meta = (it) => ({ id: it.id, cTag: it.cTag, eTag: it.eTag, size: it.size, lastModifiedDateTime: it.lmdt, parentReference: { driveId: 'D', id: 'PARENT' } });
  const commit = (p, bytes, who = 'me@example.com', { stored, versionSize } = {}) => {
    n += 1;
    let it = items.get(p);
    if (!it) { it = { id: `ID-${p.split('/').pop()}`, versions: [] }; items.set(p, it); }
    const keep = stored ?? bytes;
    it.bytes = Buffer.from(keep);
    it.size = it.bytes.length;
    // tick 0: every save in the same second (Graph's lastModifiedDateTime has one-second precision)
    it.cTag = `c${n}`; it.eTag = `e${n}`; it.lmdt = new Date(t0 + n * tick).toISOString();
    it.versions.push({ id: `${n}.0`, size: versionSize ?? it.size, lastModifiedDateTime: it.lmdt, bytes: it.bytes, lastModifiedBy: { user: { email: who } } });
    return it;
  };
  const touch = (p) => { n += 1; const it = items.get(p); it.eTag = `e${n}`; return it; }; // metadata-only change (eTag drift)
  const pathOf = (url) => {
    const m = /root:([^:?]+)/.exec(url);
    return m ? decodeURIComponent(m[1]) : null;
  };
  const byId = (id) => [...items.entries()].find(([, it]) => it.id === id);
  const ok = (body, { status = 200, bytes } = {}) => ({
    status, ok: true, headers: new Map(),
    json: async () => body ?? {},
    arrayBuffer: async () => { const b = bytes ?? Buffer.alloc(0); return b.buffer.slice(b.byteOffset, b.byteOffset + b.length); },
  });
  const state = { items, commit, touch, calls, counts: { put: 0, sessions: 0, chunks: 0, cancels: 0, restores: 0, metaGets: 0 }, sessions: new Map() };

  a._graph = async (url, opts = {}) => {
    const method = opts.method || 'GET';
    calls.push({ method, url, headers: opts.headers || {} });
    // versions
    let m = /\/items\/([^/?]+)\/versions(?:\/([^/?]+))?(\/content|\/restoreVersion)?/.exec(url);
    if (m) {
      if (versionsFail) throw graphError(404, 'itemNotFound', 'versions unavailable');
      const hit = byId(m[1]); if (!hit) throw graphError(404);
      const [p, it] = hit;
      if (!m[2]) {
        const list = hooks.listVersions ? hooks.listVersions(it.versions) : it.versions;
        return ok({ value: [...list].reverse().map(({ bytes, ...v }) => v) });
      }
      const v = it.versions.find((x) => x.id === decodeURIComponent(m[2]));
      if (!v) throw graphError(404);
      if (m[3] === '/content') { await hooks.onVersionContent?.(p, v); return ok(null, { bytes: v.bytes }); }
      if (m[3] === '/restoreVersion') { state.counts.restores++; commit(p, v.bytes, 'restore'); return ok({}, { status: 204 }); }
    }
    // the item by id (getPermissions parent lookups are not used here)
    const p = pathOf(url);
    if (url.endsWith(':/createUploadSession')) {
      const it = items.get(p);
      if (opts.headers?.['if-match'] && (!it || it.eTag !== opts.headers['if-match'])) throw graphError(412, 'preconditionFailed');
      state.counts.sessions++;
      const uploadUrl = `https://upload.test/session/${state.counts.sessions}`;
      state.sessions.set(uploadUrl, { path: p, chunks: [] , ifMatch: opts.headers?.['if-match'] || null });
      return ok({ uploadUrl });
    }
    if (url.endsWith(':/content')) {
      const it = items.get(p);
      if (method === 'PUT') {
        state.counts.put++;
        await hooks.beforePut?.(state.counts.put, p);
        const cur = items.get(p);
        if (hooks.putError) { const e = hooks.putError(state.counts.put, p); if (e) throw e; }
        if (opts.headers?.['if-match'] && (!cur || cur.eTag !== opts.headers['if-match'])) throw graphError(412, 'preconditionFailed');
        const sent = Buffer.from(opts.body);
        const stored = hooks.store?.(state.counts.put, sent) ?? sent;
        const done = commit(p, sent, 'me@example.com', { stored, versionSize: hooks.versionSize?.(state.counts.put, sent, stored) });
        const resp = { ...meta(done), size: sent.length }; // a simple PUT reports what it was sent
        await hooks.afterPut?.(state.counts.put, p);
        return ok(resp, { status: 201 });
      }
      if (!it) throw graphError(404, 'itemNotFound');
      return ok(null, { bytes: it.bytes });
    }
    if (url.includes('?$select=') && method === 'GET') {
      state.counts.metaGets++;
      await hooks.onMetaGet?.(state.counts.metaGets, p, url);
      if (folders.includes(p)) return ok({ id: `F-${p}`, folder: {}, parentReference: { driveId: 'D' } });
      const it = items.get(p);
      if (!it) { if (opts.allowNotFound) return { status: 404, ok: false, json: async () => ({}) }; throw graphError(404, 'itemNotFound'); }
      return ok(meta(it));
    }
    if (url.endsWith(':/children') && method === 'POST') {
      if (hooks.folderCreate) { const e = hooks.folderCreate(p); if (e) throw e; }
      const name = JSON.parse(opts.body).name;
      folders.push(`${p === '/' ? '' : p}/${name}`);
      return ok({ id: `F-${name}` }, { status: 201 });
    }
    if (url.endsWith('/root/children') && method === 'POST') {
      if (hooks.folderCreate) { const e = hooks.folderCreate('/'); if (e) throw e; }
      const name = JSON.parse(opts.body).name; folders.push(`/${name}`);
      return ok({ id: `F-${name}` }, { status: 201 });
    }
    throw graphError(404, 'itemNotFound', `stub: no route for ${method} ${url}`);
  };

  // Upload-session chunks go straight to fetch (pre-authenticated uploadUrl).
  const realFetch = globalThis.fetch;
  globalThis.fetch = async (url, opts = {}) => {
    const s = state.sessions.get(String(url));
    if (!s) throw new Error(`stub fetch: unexpected ${url}`);
    if (opts.method === 'DELETE') { state.counts.cancels++; s.cancelled = true; return { ok: true, status: 204 }; }
    state.counts.chunks++;
    s.chunks.push(Buffer.from(opts.body));
    const [, , end, total] = /bytes (\d+)-(\d+)\/(\d+)/.exec(opts.headers['Content-Range']).map(Number);
    if (end + 1 < total) return { ok: true, status: 202, json: async () => ({}) };
    await hooks.beforeCommit?.(s.path);
    const sent = Buffer.concat(s.chunks);
    const stored = hooks.storeLarge?.(sent) ?? sent;
    const done = commit(s.path, sent, 'me@example.com', { stored, versionSize: hooks.versionSizeLarge?.(sent, stored) });
    const resp = { ...meta(done), size: sent.length }; // the session reports what it was sent
    await hooks.afterCommit?.(s.path);
    if (hooks.noBodyOnLast) return { ok: true, status: 202, json: async () => ({}) };
    return { ok: true, status: 201, json: async () => resp };
  };
  state.restore = () => { globalThis.fetch = realFetch; };
  return state;
}

function adapter() {
  const a = new OneDriveAdapter();
  a.connection = CONN;
  a.tokens = { access_token: 'tok', expires_at: Date.now() + 3600_000 };
  return a;
}

async function withStub(opts, fn) {
  const a = adapter();
  const d = stubDrive(a, opts);
  try { return await fn(a, d); } finally { d.restore(); }
}

const puts = (d) => d.calls.filter((c) => c.method === 'PUT');

// ─── §4.1 guarded write to a deleted file ────────────────────────────

test('OW-1: guarded write, meta read 404 -> REVISION_CONFLICT file_missing, no PUT; a pre-write mismatch is stage before_write', async () => {
  await withStub({}, async (a, d) => {
    await assert.rejects(() => a.write('/shared/gone.md', 'x', { ifRevision: 'c1' }), (e) => {
      assert.equal(e.code, 'REVISION_CONFLICT');
      assert.equal(e.details.reason, 'file_missing'); assert.equal(e.details.stage, 'before_write');
      assert.match(e.message, /no longer exists/);
      return true;
    });
    assert.equal(puts(d).length, 0, 'nothing recreated');
    d.commit('/shared/a.md', Buffer.from('one'));
    await assert.rejects(() => a.write('/shared/a.md', 'two', { ifRevision: 'c-old' }),
      (e) => e.code === 'REVISION_CONFLICT' && e.details.stage === 'before_write' && e.details.actual_revision === 'c1');
  });
});

test('OW-2: unguarded write to a missing file creates it (normal create)', async () => {
  await withStub({}, async (a, d) => {
    const r = await a.write('/shared/new.md', 'hello');
    assert.equal(puts(d).length, 1);
    assert.equal(d.items.get('/shared/new.md').bytes.toString(), 'hello');
    assert.equal(r.revision, 'c1');
    assert.equal(r.superseded_by, undefined); assert.equal(r.guard_check, undefined);
  });
});

// ─── §4.2 retries carry the current tag; rewrites are guarded ─────────

test('OW-3: guarded write, durable size short once -> the rewrite carries the FIRST response\'s eTag; success', async () => {
  await withStub({ hooks: { store: (n, sent) => (n === 1 ? sent.subarray(0, sent.length - 3) : sent), versionSize: (n, sent) => sent.length } }, async (a, d) => {
    d.commit('/shared/a.md', Buffer.from('old'));
    const r = await a.write('/shared/a.md', 'new content', { ifRevision: 'c1' });
    const p = puts(d);
    assert.equal(p.length, 2);
    assert.equal(p[0].headers['if-match'], 'e1', 'first PUT: the pre-write eTag');
    assert.equal(p[1].headers['if-match'], 'e2', 'rewrite: the first response\'s eTag, not the pre-write one');
    assert.equal(r.revision, 'c3');
    assert.equal(d.items.get('/shared/a.md').bytes.toString(), 'new content');
  });
});

test('OW-4: the rewrite gets 412 and the cTag changed -> guarded verify conflict / unguarded superseded_before_retry', async () => {
  for (const guarded of [true, false]) {
    const hooks = {
      store: (n, sent) => (n === 1 ? sent.subarray(0, sent.length - 2) : sent),
      versionSize: (n, sent) => sent.length,
      // Another writer saves between our size check and our rewrite.
      beforePut: (n, p) => { if (n === 2) d.commit(p, Buffer.from('their content'), 'them@example.com'); },
    };
    let d;
    await withStub({ hooks }, async (a, dd) => {
      d = dd;
      d.commit('/shared/a.md', Buffer.from('old'));
      await assert.rejects(() => a.write('/shared/a.md', 'our content', guarded ? { ifRevision: 'c1' } : {}), (e) => {
        if (guarded) {
          assert.equal(e.code, 'REVISION_CONFLICT'); assert.equal(e.details.stage, 'verify');
          assert.equal(e.details.our_write_current, null); assert.equal(e.details.our_revision, 'c2');
        } else {
          assert.equal(e.code, 'AIFS_WRITE_VERIFY_FAILED'); assert.equal(e.details.reason, 'superseded_before_retry');
          assert.match(e.message, /another write replaced it before it could be retried/);
        }
        return true;
      });
      assert.equal(d.items.get('/shared/a.md').bytes.toString(), 'their content', 'their save is never overwritten');
    });
  }
});

test('OW-4b: the rewrite gets 412 but the cTag is unchanged (eTag drift) -> eTag refreshed, retried once, success', async () => {
  let d;
  const hooks = {
    store: (n, sent) => (n === 1 ? sent.subarray(0, 4) : sent),
    versionSize: (n, sent) => sent.length,
    beforePut: (n, p) => { if (n === 2) d.touch(p); },
  };
  await withStub({ hooks }, async (a, dd) => {
    d = dd;
    const r = await a.write('/shared/b.md', 'complete body');
    const p = puts(d);
    assert.equal(p.length, 3, 'first PUT, the refused rewrite, the retried rewrite');
    assert.equal(p[1].headers['if-match'], 'e1');
    assert.equal(p[2].headers['if-match'], 'e2', 'the drifted eTag');
    assert.ok(r.revision);
    assert.equal(d.items.get('/shared/b.md').bytes.toString(), 'complete body');
  });
});

test('OW-4c: a guarded follower lands between our upload and the size check; ours complete -> success with superseded_by, no rewrite', async () => {
  let d;
  const hooks = { afterPut: (n, p) => { if (n === 1) d.commit(p, Buffer.from('follower content!'), 'them@example.com'); } };
  for (const [guarded, tick] of [[true, 1000], [false, 1000], [true, 0], [false, 0]]) { // tick 0: all saves in one second
    await withStub({ hooks, tick }, async (a, dd) => {
      d = dd;
      d.commit('/shared/c.md', Buffer.from('v1'));
      const r = await a.write('/shared/c.md', 'our content', guarded ? { ifRevision: 'c1' } : {});
      assert.equal(r.revision, 'c2'); assert.equal(r.superseded_by, 'c3');
      assert.equal(puts(d).length, 1, 'no rewrite');
      assert.equal(d.items.get('/shared/c.md').bytes.toString(), 'follower content!');
    });
  }
});

test('OW-4c (end marker): superseded, our version checked by its content -> success', async () => {
  let d;
  const hooks = { afterPut: (n, p) => { if (n === 1) d.commit(p, Buffer.from(`theirs${MARK}`), 'them@example.com'); } };
  await withStub({ hooks }, async (a, dd) => {
    d = dd;
    const r = await a.write('/shared/m.md', `ours${MARK}`);
    assert.equal(r.superseded_by, 'c2');
    assert.ok(d.calls.some((c) => /\/versions\/1\.0\/content$/.test(c.url)), 'our version\'s content read');
  });
});

test('OW-4d: head moved and ours torn, or ours not identifiable -> guarded verify (our_write_current null) / unguarded AIFS_WRITE_VERIFY_FAILED', async () => {
  // The write's handling of each versions-rule result (the rule itself is the next test).
  for (const [result, guardedReason, unguardedReason] of [['torn', 'torn_then_superseded', 'superseded_before_retry'], ['unverifiable', 'unverifiable', 'unverifiable']]) {
    for (const guarded of [true, false]) {
      let d;
      const hooks = { afterPut: (n, p) => { if (n === 1) d.commit(p, Buffer.from('theirs'), 'them@example.com'); } };
      await withStub({ hooks }, async (a, dd) => {
        d = dd;
        d.commit('/shared/d.md', Buffer.from('v1'));
        a._supersededCheck = async () => result;
        await assert.rejects(() => a.write('/shared/d.md', 'ours!', guarded ? { ifRevision: 'c1' } : {}), (e) => {
          if (guarded) {
            assert.equal(e.code, 'REVISION_CONFLICT'); assert.equal(e.details.stage, 'verify');
            assert.equal(e.details.reason, guardedReason); assert.equal(e.details.our_write_current, null);
            assert.equal(e.details.actual_revision, 'c3');
            // Same message as gdrive, never the library default "Re-read, re-apply changes, and retry."
            assert.equal(e.message, `Your write to /shared/d.md may not have been saved completely, and another write replaced it before it could be retried (${guardedReason}). Read /shared/d.md before doing anything else, and re-apply your change only if it is missing.`);
            assert.equal('message' in e.details, false);
          } else {
            assert.equal(e.code, 'AIFS_WRITE_VERIFY_FAILED'); assert.equal(e.details.reason, unguardedReason);
            assert.equal(e.details.current_revision, 'c3');
            assert.match(e.message, result === 'unverifiable' ? /couldn't be confirmed complete/ : /was incomplete/);
          }
          return true;
        });
        assert.equal(puts(d).length, 1, 'never rewritten over their save');
      });
    }
  }
});

test('OW-4d (versions rule): torn when our version is short; unverifiable when no single version matches ours or versions fail', async () => {
  const a = adapter();
  const ours = { id: 'X', lastModifiedDateTime: '2026-12-01T10:00:02.000Z', size: 10 };
  const list = (vs) => { a._listVersions = async () => vs; };
  list([{ id: '3.0', lastModifiedDateTime: '2026-12-01T10:00:03Z', size: 5 }, { id: '2.0', lastModifiedDateTime: '2026-12-01T10:00:02Z', size: 10 }]);
  assert.equal(await a._supersededCheck({ base: BASE, ours, payloadLength: 10 }), 'superseded');
  assert.equal(await a._supersededCheck({ base: BASE, ours: { ...ours }, payloadLength: 12 }), 'torn');
  list([{ id: '2.0', lastModifiedDateTime: '2026-12-01T10:00:02Z', size: 10 }, { id: '2.1', lastModifiedDateTime: '2026-12-01T10:00:02Z', size: 10 }]);
  assert.equal(await a._supersededCheck({ base: BASE, ours, payloadLength: 10 }), 'unverifiable', 'two candidates');
  list([{ id: '9.0', lastModifiedDateTime: '2026-12-01T10:00:09Z', size: 10 }]);
  assert.equal(await a._supersededCheck({ base: BASE, ours, payloadLength: 10 }), 'unverifiable', 'none matches');
  a._listVersions = async () => { throw new Error('versioning off'); };
  assert.equal(await a._supersededCheck({ base: BASE, ours, payloadLength: 10 }), 'unverifiable');
  list([{ id: '2.0', lastModifiedDateTime: '2026-12-01T10:00:02Z', size: 10 }]);
  assert.equal(await a._supersededCheck({ base: BASE, ours, payloadLength: 10 }), 'drift', 'no newer version');
});

test('OW-4d (versions order): decided by list position; same-second versions settled by numeric ids, else unverifiable / unconfirmed', async () => {
  const a = adapter();
  const T = '2026-12-01T10:00:02Z';
  const ours = { id: 'X', lastModifiedDateTime: T, size: 10 };
  const list = (vs) => { a._listVersions = async () => vs; };
  // A newer version in the same second, listed first -> superseded (time alone would say drift).
  list([{ id: '3.0', lastModifiedDateTime: T, size: 5 }, { id: '2.0', lastModifiedDateTime: T, size: 10 }]);
  assert.equal(await a._supersededCheck({ base: BASE, ours, payloadLength: 10 }), 'superseded');
  // Ours listed first, an older version in the same second -> drift.
  list([{ id: '2.0', lastModifiedDateTime: T, size: 10 }, { id: '1.0', lastModifiedDateTime: T, size: 5 }]);
  assert.equal(await a._supersededCheck({ base: BASE, ours, payloadLength: 10 }), 'drift');
  // Same second and ids that don't settle the order -> unverifiable, never drift.
  list([{ id: 'current', lastModifiedDateTime: T, size: 10 }, { id: 'older', lastModifiedDateTime: T, size: 5 }]);
  assert.equal(await a._supersededCheck({ base: BASE, ours, payloadLength: 10 }), 'unverifiable');
  // Ids or times against the list order -> unverifiable.
  list([{ id: '1.0', lastModifiedDateTime: T, size: 10 }, { id: '2.0', lastModifiedDateTime: '2026-12-01T10:00:01Z', size: 5 }]);
  assert.equal(await a._supersededCheck({ base: BASE, ours, payloadLength: 10 }), 'unverifiable');
  list([{ id: '2.0', lastModifiedDateTime: T, size: 10 }, { id: '3.0', lastModifiedDateTime: '2026-12-01T10:00:09Z', size: 5 }]);
  assert.equal(await a._supersededCheck({ base: BASE, ours, payloadLength: 10 }), 'unverifiable');
  // The after-commit check: a foreign version between checked and ours, all in one second.
  const checked = { lastModifiedDateTime: T, size: 3 };
  const big = { id: 'X', lastModifiedDateTime: T, size: 99, cTag: 'cOurs' };
  list([{ id: '3.0', lastModifiedDateTime: T, size: 99 }, { id: '2.0', lastModifiedDateTime: T, size: 7 }, { id: '1.0', lastModifiedDateTime: T, size: 3 }]);
  a._graph = async () => { throw new Error('stop at the content read'); };
  a._currentCTag = async () => 'cOurs';
  await assert.rejects(() => a._afterCommitCheck({ path: '/p', addr: {}, base: BASE, ifRevision: 'c1', checked, ours: big, content: 'x' }),
    (e) => e.code === 'REVISION_CONFLICT' && e.details.other_revision === '2.0');
  list([{ id: '3.0', lastModifiedDateTime: T, size: 99 }, { id: '1.0', lastModifiedDateTime: T, size: 3 }]);
  assert.equal(await a._afterCommitCheck({ path: '/p', addr: {}, base: BASE, ifRevision: 'c1', checked, ours: big, content: 'x' }), 'ok');
  list([{ id: 'b', lastModifiedDateTime: T, size: 99 }, { id: 'a', lastModifiedDateTime: T, size: 3 }]);
  assert.equal(await a._afterCommitCheck({ path: '/p', addr: {}, base: BASE, ifRevision: 'c1', checked, ours: big, content: 'x' }), 'unconfirmed', 'same second, ids don\'t settle it: never ok');
});

test('OW-4e: head cTag differs but no newer version (drift), then the head is torn -> tags re-baselined; the guarded rewrite runs and succeeds', async () => {
  for (const tick of [1000, 0]) { // tick 0: the earlier version and ours in the same second
    let d;
    const hooks = {
      store: (n, sent) => (n === 1 ? sent.subarray(0, 5) : sent),
      versionSize: (n, sent) => sent.length,
      // SharePoint post-processing: a new cTag and eTag on the same version, no new version.
      afterPut: (n, p) => { if (n === 1) { const it = d.items.get(p); it.cTag = 'c-drift'; it.eTag = 'e-drift'; } },
    };
    await withStub({ hooks, tick }, async (a, dd) => {
      d = dd;
      d.commit('/shared/e.md', Buffer.from('v1'));
      const r = await a.write('/shared/e.md', 'a longer body', { ifRevision: 'c1' });
      const p = puts(d);
      assert.equal(p.length, 2);
      assert.equal(p[1].headers['if-match'], 'e-drift', 'the rewrite uses the re-baselined eTag');
      assert.equal(r.revision, 'c3'); assert.equal(r.superseded_by, undefined);
      assert.equal(d.items.get('/shared/e.md').bytes.toString(), 'a longer body');
    });
  }
});

test('OW-5: end-marker rewrite uses the current tag; the tag is taken from each response', async () => {
  const body = `content${MARK}`;
  const hooks = {
    // same length, marker lost on the first upload
    store: (n, sent) => (n === 1 ? Buffer.from(sent.toString().replace('AIFS:FILE-END', 'XXXXXXXXXXXXX')) : sent),
  };
  await withStub({ hooks }, async (a, d) => {
    d.commit('/shared/s.md', Buffer.from('v1'));
    const r = await a.write('/shared/s.md', body, { ifRevision: 'c1' });
    const p = puts(d);
    assert.equal(p.length, 2);
    assert.equal(p[0].headers['if-match'], 'e1'); assert.equal(p[1].headers['if-match'], 'e2');
    assert.equal(r.revision, 'c3');
    assert.ok(d.items.get('/shared/s.md').bytes.toString().endsWith(MARK));
  });
});

test('OW-6: large upload whose last chunk returns no body -> the rewrite reads the tag first and uses it on createUploadSession', async () => {
  const big = 'x'.repeat(5 * MB);
  let sessions = 0;
  const hooks = {
    noBodyOnLast: true,
    storeLarge: (sent) => { sessions++; return sessions === 1 ? sent.subarray(0, sent.length - 10) : sent; },
  };
  await withStub({ hooks }, async (a, d) => {
    const r = await a.write('/shared/big.bin', big);
    const created = d.calls.filter((c) => c.url.endsWith(':/createUploadSession'));
    assert.equal(created.length, 2);
    assert.equal(created[0].headers['if-match'], undefined, 'an unguarded first upload has no If-Match');
    assert.equal(created[1].headers['if-match'], 'e1', 'the rewrite uses the tag read after the bodiless last chunk');
    assert.equal(r.revision, 'c2');
    assert.equal(d.counts.cancels, 0);
  });
});

test('OW-7: first PUT 412 (a write landed between our check and our PUT) -> before_write conflict with the current cTag', async () => {
  let d;
  const hooks = { beforePut: (n, p) => { if (n === 1) d.commit(p, Buffer.from('theirs'), 'them@example.com'); } };
  await withStub({ hooks }, async (a, dd) => {
    d = dd;
    d.commit('/shared/f.md', Buffer.from('v1'));
    await assert.rejects(() => a.write('/shared/f.md', 'ours', { ifRevision: 'c1' }),
      (e) => e.code === 'REVISION_CONFLICT' && e.details.stage === 'before_write' && e.details.actual_revision === 'c2');
    assert.equal(d.items.get('/shared/f.md').bytes.toString(), 'theirs');
  });
});

// ─── §4.3 refused creates ────────────────────────────────────────────

test('OW-8: a folder create refused (403) -> ACCESS_DENIED "You don\'t have permission to create files in {folder}", action create', async () => {
  await withStub({ folders: ['/shared', '/shared/ro'], hooks: { folderCreate: () => graphError(403, 'accessDenied', 'Access denied') } }, async (a) => {
    await assert.rejects(() => a.write('/shared/ro/sub/new.md', 'x'), (e) => {
      assert.equal(e.code, 'ACCESS_DENIED');
      assert.equal(e.message, 'You don\'t have permission to create files in /shared/ro.');
      assert.deepEqual(e.toResponse(), { error: 'ACCESS_DENIED', message: e.message, path: '/shared/ro/sub', folder: '/shared/ro', action: 'create' });
      return true;
    });
  });
});

test('OW-9: file PUT 403 on a new file -> the create message; on an existing file -> today\'s message', async () => {
  await withStub({ hooks: { putError: () => graphError(403, 'accessDenied', 'Access denied') } }, async (a, d) => {
    await assert.rejects(() => a.write('/shared/new.md', 'x'), (e) => e.code === 'ACCESS_DENIED'
      && e.message === 'You don\'t have permission to create files in /shared.' && e.details.action === 'create' && e.details.folder === '/shared');
    d.commit('/shared/old.md', Buffer.from('v1'));
    await assert.rejects(() => a.write('/shared/old.md', 'x'), (e) => e.code === 'ACCESS_DENIED'
      && /Permission denied to access: \/shared\/old\.md/.test(e.message) && e.details.action === undefined);
    await assert.rejects(() => a.write('/shared/old.md', 'x', { ifRevision: 'c1' }), (e) => e.code === 'ACCESS_DENIED' && e.details.action === undefined);
  });
});

test('OW-14: file PUT 403 quotaLimitReached is not a refused create (BACKEND_ERROR with reason); accessDenied is', async () => {
  await withStub({ hooks: { putError: () => graphError(403, 'quotaLimitReached', 'Quota exceeded') } }, async (a) => {
    await assert.rejects(() => a.write('/shared/q.md', 'x'), (e) => e.code === 'BACKEND_ERROR' && e.details.reason === 'quotaLimitReached'
      && !/permission to create/.test(e.message));
  });
  await withStub({ hooks: { putError: () => graphError(403, 'accessDenied', 'Access denied') } }, async (a) => {
    await assert.rejects(() => a.write('/shared/q.md', 'x'), (e) => e.code === 'ACCESS_DENIED' && e.details.action === 'create');
  });
  // A policy refusal (notAllowed) stays a refusal (classify403: every other reason is 'permission').
  await withStub({ hooks: { putError: () => graphError(403, 'notAllowed', 'Blocked by policy') } }, async (a) => {
    await assert.rejects(() => a.write('/shared/q.md', 'x'), (e) => e.code === 'ACCESS_DENIED' && e.details.action === 'create');
  });
});

test('OW-15: a writeBatch entry failing with a refused create carries folder and action; success entries carry superseded_by', async () => {
  let d;
  const hooks = {
    putError: (n, p) => (p === '/shared/denied.md' ? graphError(403, 'accessDenied', 'Access denied') : null),
    afterPut: (n, p) => { if (p === '/shared/ok.md') d.commit(p, Buffer.from('someone after us'), 'them@example.com'); },
  };
  await withStub({ hooks }, async (a, dd) => {
    d = dd;
    const r = await a.writeBatch([{ path: '/shared/ok.md', content: 'ours' }, { path: '/shared/denied.md', content: 'x' }]);
    assert.equal(r.succeeded, 1); assert.equal(r.failed, 1);
    const [ok, bad] = r.results;
    assert.equal(ok.success, true); assert.equal(ok.superseded_by, 'c2');
    assert.equal(bad.error.code, 'ACCESS_DENIED');
    assert.equal(bad.error.folder, '/shared'); assert.equal(bad.error.action, 'create'); assert.equal(bad.error.path, '/shared/denied.md');
  });
});

// ─── §4.4 base64 read ────────────────────────────────────────────────

test('OW-10: read with encoding base64 returns base64: + the exact bytes, for text and binary; without it unchanged', async () => {
  await withStub({}, async (a, d) => {
    d.commit('/shared/t.txt', Buffer.from('hello é'));
    const bin = Buffer.from([0, 1, 2, 255, 0, 10]);
    d.commit('/shared/b.bin', bin);
    assert.equal(await a.read('/shared/t.txt', { encoding: 'base64' }), `base64:${Buffer.from('hello é').toString('base64')}`);
    assert.equal(await a.read('/shared/b.bin', { encoding: 'base64' }), `base64:${bin.toString('base64')}`);
    assert.equal(await a.read('/shared/t.txt'), 'hello é');
    assert.equal(await a.read('/shared/t.txt', { encoding: 'utf8' }), 'hello é', 'other values are ignored');
    assert.equal(await a.read('/shared/b.bin'), `base64:${bin.toString('base64')}`, 'binary without encoding: today\'s form');
  });
});

// ─── upload sessions > 4 MB (§4.2 steps 1-4; decision 44 option c) ────

const BIG = (c = 'a') => c.repeat(5 * MB);

test('OW-12: guarded 5 MB write; the cTag changes before the last chunk -> session cancelled, changed_during_upload, no commit', async () => {
  let d;
  const hooks = {
    // the pre-commit check is the only cTag,eTag-only GET before the commit
    onMetaGet: (n, p, url) => { if (url.endsWith('?$select=cTag,eTag') && !d.changed) { d.changed = true; d.commit(p, Buffer.from('theirs'), 'them@example.com'); } },
  };
  await withStub({ hooks }, async (a, dd) => {
    d = dd;
    d.commit('/shared/big.md', Buffer.from('v1'));
    await assert.rejects(() => a.write('/shared/big.md', BIG(), { ifRevision: 'c1' }), (e) => e.code === 'REVISION_CONFLICT'
      && e.details.reason === 'changed_during_upload' && e.details.stage === 'before_write' && e.details.actual_revision === 'c2');
    assert.equal(d.counts.cancels, 1, 'DELETE uploadUrl');
    assert.equal(d.items.get('/shared/big.md').bytes.toString(), 'theirs', 'nothing committed');
    assert.equal(d.calls.filter((c) => c.url.endsWith(':/createUploadSession'))[0].headers['if-match'], 'e1');
  });
});

test('OW-13: guarded 5 MB write, no change -> one pre-commit check, after-commit check ok, success', async () => {
  for (const tick of [1000, 0]) { // tick 0: the checked version and ours in the same second
    await withStub({ tick }, async (a, d) => {
      d.commit('/shared/big.md', Buffer.from('v1'));
      const r = await a.write('/shared/big.md', BIG(), { ifRevision: 'c1' });
      assert.equal(r.revision, 'c2'); assert.equal(r.guard_check, undefined);
      assert.equal(d.counts.cancels, 0); assert.equal(d.counts.restores, 0);
      const pre = d.calls.filter((c) => c.method === 'GET' && c.url.endsWith('?$select=cTag,eTag'));
      assert.equal(pre.length, 1, 'the pre-commit GET is made once');
      assert.ok(d.calls.some((c) => c.url.endsWith('/items/ID-big.md/versions')), 'versions read after commit');
    });
  }
});

test('OW-16: a version slipped in between the checked one and ours at commit; head still ours -> restored, after_write conflict, our_write_current false', async () => {
  for (const tick of [1000, 0]) { // tick 0: checked, theirs and ours all in one second
    let d;
    const hooks = { beforeCommit: (p) => d.commit(p, Buffer.from('their save'), 'them@example.com') };
    await withStub({ hooks, tick }, async (a, dd) => {
      d = dd;
      d.commit('/shared/big.md', Buffer.from('v1'));
      await assert.rejects(() => a.write('/shared/big.md', BIG(), { ifRevision: 'c1' }), (e) => {
        assert.equal(e.code, 'REVISION_CONFLICT'); assert.equal(e.details.stage, 'after_write');
        assert.equal(e.details.restored, true); assert.equal(e.details.our_write_current, false);
        assert.equal(e.details.other_revision, '2.0'); assert.equal(e.details.our_revision, 'c3');
        assert.deepEqual(e.details.other_revisions.map((x) => x.id), ['2.0']);
        assert.equal(e.details.other_revisions[0].author, 'them@example.com');
        assert.match(e.message, /its version has been put back/);
        return true;
      });
      assert.equal(d.counts.restores, 1);
      assert.equal(d.items.get('/shared/big.md').bytes.toString(), 'their save', 'their version is current again');
    });
  }
});

test('OW-17: as OW-16, but the head moved before restoreVersion -> not restored, our_write_current null, versions named', async () => {
  let d;
  const hooks = {
    beforeCommit: (p) => d.commit(p, Buffer.from('their save'), 'them@example.com'),
    onVersionContent: (p) => { if (!d.moved) { d.moved = true; d.commit(p, Buffer.from('a third save'), 'third@example.com'); } },
  };
  await withStub({ hooks }, async (a, dd) => {
    d = dd;
    d.commit('/shared/big.md', Buffer.from('v1'));
    await assert.rejects(() => a.write('/shared/big.md', BIG(), { ifRevision: 'c1' }), (e) => {
      assert.equal(e.code, 'REVISION_CONFLICT'); assert.equal(e.details.stage, 'after_write');
      assert.equal(e.details.restored, false); assert.equal(e.details.reason, 'changed_again');
      assert.equal(e.details.our_write_current, null);
      assert.equal(e.details.other_revision, '2.0');
      assert.match(e.message, /may already be in the file; read it before doing anything else/);
      assert.match(e.message, /Version history/);
      return true;
    });
    assert.equal(d.counts.restores, 0);
  });
});

test('OW-17b: the version to put back is incomplete (no end marker) -> not restored, other_incomplete, our_write_current true', async () => {
  let d;
  const hooks = { beforeCommit: (p) => d.commit(p, Buffer.from('their save without the marker'), 'them@example.com') };
  await withStub({ hooks }, async (a, dd) => {
    d = dd;
    d.commit('/shared/big.md', Buffer.from('v1'));
    await assert.rejects(() => a.write('/shared/big.md', `${BIG()}${MARK}`, { ifRevision: 'c1' }), (e) => e.code === 'REVISION_CONFLICT'
      && e.details.restored === false && e.details.reason === 'other_incomplete' && e.details.our_write_current === true
      && /Don't make your change again/.test(e.message));
    assert.equal(d.counts.restores, 0);
  });
});

test('OW-17c: something saves again while the restore happens -> restored "uncertain", our_write_current false, the slipped version named', async () => {
  for (const tick of [1000, 0]) { // tick 0: every save in one second
    let d;
    const hooks = { beforeCommit: (p) => d.commit(p, Buffer.from('their save'), 'them@example.com') };
    await withStub({ hooks, tick }, async (a, dd) => {
      d = dd;
      d.commit('/shared/big.md', Buffer.from('v1'));
      const realGraph = a._graph;
      a._graph = async (url, opts = {}) => {
        if (/\/restoreVersion$/.test(url)) d.commit('/shared/big.md', Buffer.from('slipped in'), 'fourth@example.com');
        return realGraph(url, opts);
      };
      await assert.rejects(() => a.write('/shared/big.md', BIG(), { ifRevision: 'c1' }), (e) => e.code === 'REVISION_CONFLICT'
        && e.details.restored === 'uncertain' && e.details.our_write_current === false
        && e.details.overwritten_revisions.some((v) => v.author === 'fourth@example.com')
        && /may already contain your change/.test(e.message));
    });
  }
});

test('OW-18: the versions list fails (or versioning is off) -> success with guard_check "unconfirmed"', async () => {
  await withStub({ versionsFail: true }, async (a, d) => {
    d.commit('/shared/big.md', Buffer.from('v1'));
    const r = await a.write('/shared/big.md', BIG(), { ifRevision: 'c1' });
    assert.equal(r.guard_check, 'unconfirmed'); assert.equal(r.revision, 'c2');
  });
});

test('OW-19: no single version matches ours by lastModifiedDateTime + size, or the order is ambiguous -> guard_check "unconfirmed", no restore', async () => {
  const cases = [
    // no version matches ours (sizes reported differently)
    (vs) => vs.map((v) => ({ ...v, size: v.size + 1 })),
    // one second, and ids that can't settle the order
    (vs) => vs.map((v, i) => ({ ...v, id: `v${i}`, lastModifiedDateTime: '2026-12-01T10:00:00Z' })),
  ];
  for (const listVersions of cases) {
    let d;
    const hooks = { beforeCommit: (p) => d.commit(p, Buffer.from('their save'), 'them@example.com'), listVersions };
    await withStub({ hooks }, async (a, dd) => {
      d = dd;
      d.commit('/shared/big.md', Buffer.from('v1'));
      const r = await a.write('/shared/big.md', BIG(), { ifRevision: 'c1' });
      assert.equal(r.guard_check, 'unconfirmed');
      assert.equal(d.counts.restores, 0);
    });
  }
});

test('OW-20: an unguarded write\'s rewrite, then a foreign version after it -> nothing restored: superseded_by (ours complete) or superseded_before_retry (torn), no REVISION_CONFLICT', async () => {
  for (const tornRewrite of [false, true]) {
    let d; let sessions = 0;
    const hooks = {
      storeLarge: (sent) => { sessions++; return sessions === 1 || tornRewrite ? sent.subarray(0, sent.length - 7) : sent; },
      versionSizeLarge: (sent, stored) => stored.length,
      afterCommit: (p) => { if (sessions === 2) d.commit(p, Buffer.from('their save'), 'them@example.com'); },
    };
    await withStub({ hooks }, async (a, dd) => {
      d = dd;
      d.commit('/shared/big.md', Buffer.from('v1'));
      a._supersededCheck = async (args) => (tornRewrite ? 'torn' : 'superseded');
      const p = a.write('/shared/big.md', BIG());
      if (tornRewrite) {
        await assert.rejects(() => p, (e) => e.code === 'AIFS_WRITE_VERIFY_FAILED' && e.details.reason === 'superseded_before_retry');
      } else {
        const r = await p;
        assert.equal(r.superseded_by, 'c4');
      }
      assert.equal(d.counts.restores, 0, 'an unguarded write never restores another version');
      assert.equal(d.items.get('/shared/big.md').bytes.toString(), 'their save');
      const created = d.calls.filter((c) => c.url.endsWith(':/createUploadSession'));
      assert.equal(created[1].headers['if-match'], 'e2', 'the rewrite is conditional on our own upload');
    });
  }
});

// ─── through the executor: superseded_by reaches the aifs_write result ──

const here = path.dirname(fileURLToPath(import.meta.url));
const EXEC = path.join(here, '..', 'exec.mjs');
const GRAPH_STUB = `
const items = new Map(); let n = 0;
const t0 = Date.parse('2026-12-01T10:00:00Z');
const tick = Number(process.env.STUB_TICK ?? 1000); // 0: every save in the same second
const res = (status, body, bytes) => ({ ok: status >= 200 && status < 300, status, statusText: '', headers: new Map(),
  json: async () => body ?? {}, arrayBuffer: async () => { const b = bytes ?? Buffer.alloc(0); return b.buffer.slice(b.byteOffset, b.byteOffset + b.length); } });
const commit = (p, bytes, who) => { n++; let it = items.get(p); if (!it) { it = { id: 'ITEM', versions: [] }; items.set(p, it); }
  it.bytes = Buffer.from(bytes); it.cTag = 'c' + n; it.eTag = 'e' + n; it.lmdt = new Date(t0 + n * tick).toISOString();
  it.versions.push({ id: n + '.0', size: it.bytes.length, lastModifiedDateTime: it.lmdt, lastModifiedBy: { user: { email: who } } }); return it; };
globalThis.fetch = async (url, opts = {}) => {
  const u = decodeURIComponent(String(url)); const method = opts.method || 'GET';
  const m = /root:([^:?]+)/.exec(u); const p = m ? m[1] : null;
  if (/\\/items\\/ITEM\\/versions$/.test(u)) return res(200, { value: [...items.get('/shared/x.md').versions].reverse() });
  if (p === '/shared' && method === 'GET') return res(200, { id: 'F', folder: {} });
  if (p === '/shared/x.md' && u.endsWith(':/content') && method === 'PUT') {
    const it = commit(p, Buffer.from(opts.body), 'me@example.com');
    const out = { id: it.id, cTag: it.cTag, eTag: it.eTag, size: it.bytes.length, lastModifiedDateTime: it.lmdt };
    commit(p, Buffer.from('a later save'), 'them@example.com');
    return res(201, out);
  }
  if (p === '/shared/x.md' && u.includes('$select=')) { const it = items.get(p); return it ? res(200, { id: it.id, cTag: it.cTag, eTag: it.eTag, size: it.bytes.length, lastModifiedDateTime: it.lmdt }) : res(404, {}); }
  return res(404, { error: { code: 'itemNotFound', message: 'stub' } });
};
`;

async function execInstall() {
  const root = await mkdtemp(path.join(os.tmpdir(), 'od-exec-write-'));
  const creds = path.join(root, '.agent-index', 'credentials');
  await mkdir(creds, { recursive: true });
  await writeFile(path.join(creds, 'onedrive.json'), JSON.stringify({ access_token: 'SECRET-TOKEN-xyz', refresh_token: 'r', expires_at: Date.now() + 3600_000 }));
  await writeFile(path.join(root, 'agent-index.json'), JSON.stringify({ remote_filesystem: {
    backend: 'onedrive', connection: CONN, auth: { method: 'per-member', credential_store: '.agent-index/credentials/' } } }));
  const stub = path.join(root, 'graph-stub.mjs');
  await writeFile(stub, GRAPH_STUB);
  const run = (tool, args, env = {}) => spawnSync(process.execPath, ['--no-warnings', '--import', pathToFileURL(stub).href, EXEC, tool,
    JSON.stringify(args)], {
    encoding: 'utf8', env: { ...process.env, AIFS_CONFIG_PATH: path.join(root, 'agent-index.json'), HTTPS_PROXY: '', https_proxy: '', AIFS_VERBOSE: '', ...env },
  });
  return { root, creds, run, cleanup: () => rm(root, { recursive: true, force: true }) };
}

test('OW-4c through the executor: aifs_write returns superseded_by', async () => {
  for (const tick of ['1000', '0']) { // '0': our save and the later one in the same second
    const t = await execInstall();
    try {
      const r = t.run('aifs_write', { path: '/shared/x.md', content: 'our content' }, { STUB_TICK: tick });
      assert.equal(r.status, 0, r.stdout + r.stderr);
      const out = JSON.parse(r.stdout);
      assert.equal(out.success, true); assert.equal(out.revision, 'c1'); assert.equal(out.superseded_by, 'c2');
    } finally { await t.cleanup(); }
  }
});

test('executor, AIFS_VERBOSE=1: Graph calls and resolution steps with timings and a summary on stderr; no token or content; the path cache is scoped to the library', async () => {
  const t = await execInstall();
  try {
    const r = t.run('aifs_write', { path: '/shared/x.md', content: 'secret file content' }, { AIFS_VERBOSE: '1' });
    assert.equal(r.status, 0, r.stdout + r.stderr);
    assert.match(r.stderr, /aifs: \[\+\d+ms\] graph PUT \/sites\/S\/drives\/D\/root:\/shared\/x\.md:\/content \(\d+ ms\) -> 201/);
    assert.match(r.stderr, /graph GET \/sites\/S\/drives\/D\/items\/ITEM\/versions \(\d+ ms\) -> 200/);
    assert.match(r.stderr, /ensure \/shared: exists/);
    assert.match(r.stderr, /aifs_write done: \d+ backend call\(s\), \d+ ms in backend calls, cache \d+ hit\(s\) \/ \d+ miss\(es\)/);
    assert.doesNotMatch(r.stderr, /SECRET-TOKEN|Bearer|secret file content/);
    const cache = JSON.parse(await (await import('node:fs/promises')).readFile(path.join(t.creds, 'path-cache.json'), 'utf8'));
    assert.equal(cache.schema, 2); assert.equal(cache.drive_id, 'S|D');
    assert.equal(cache.entries['/shared/x.md'].id, 'ITEM');
    // Without verbose: nothing on stderr but the org-map note.
    const quiet = t.run('aifs_write', { path: '/shared/x.md', content: 'again' });
    assert.doesNotMatch(quiet.stderr, /graph PUT/);
  } finally { await t.cleanup(); }
});

test('executor: a read that resolves nothing new leaves path-cache.json untouched (saved only when it changed)', async () => {
  const t = await execInstall();
  try {
    const fsp = await import('node:fs/promises');
    const cachePath = path.join(t.creds, 'path-cache.json');
    const saved = { schema: 2, drive_id: 'S|D', timestamp: Date.now() - 60_000, entries: { '/shared/x.md': { id: 'ITEM', type: 'file' } } };
    await fsp.writeFile(cachePath, JSON.stringify(saved));
    const before = await fsp.stat(cachePath);
    await new Promise((res) => setTimeout(res, 30));
    t.run('aifs_exists', { path: '/nothing-here.md' }); // a 404 on an uncached path: nothing to save
    const after = await fsp.stat(cachePath);
    assert.equal(after.mtimeMs, before.mtimeMs);
    assert.deepEqual(JSON.parse(await fsp.readFile(cachePath, 'utf8')), saved);
  } finally { await t.cleanup(); }
});
