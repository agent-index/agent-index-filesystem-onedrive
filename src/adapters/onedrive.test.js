// Unit tests for OneDriveAdapter pure logic — no network.
// Covers: Graph address construction (absolute + id-anchor), id-anchor-aware
// path helpers, sentinel detection, and the no-secret guard. Live Graph
// behaviour (auth, ops, probes P1–P4) is covered by the stage-4 test plan
// against the real dev tenant.

import { test } from 'node:test';
import assert from 'node:assert/strict';
import { mkdtemp, readFile, rm } from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import { NotProvisionedError } from '@agent-index/filesystem/errors';
import { OneDriveAdapter, detectSentinel } from './onedrive.js';

function makeAdapter(connection = { tenant_id: 't', client_id: 'c', site_id: 'S', drive_id: 'D' }) {
  const a = new OneDriveAdapter();
  a.connection = connection;
  return a;
}

test('detectSentinel: recognizes each encoding, ignores binary', () => {
  assert.equal(detectSentinel('body\n<!-- AIFS:FILE-END -->'), 'md');
  assert.equal(detectSentinel('code;\n// AIFS:FILE-END'), 'slash');
  assert.equal(detectSentinel('text\n# AIFS:FILE-END'), 'hash');
  assert.equal(detectSentinel('{"a":1,"_file_end":"AIFS:FILE-END"}'), 'json');
  assert.equal(detectSentinel('no marker here'), null);
  assert.equal(detectSentinel('base64:AAAA'), null);
});

test('_addr: absolute root and nested paths use SharePoint library drive', () => {
  const a = makeAdapter();
  const root = a._addr('/');
  assert.equal(root.meta, '/sites/S/drives/D/root');
  assert.equal(root.child, '/sites/S/drives/D/root/children');

  const nested = a._addr('/shared/projects/x.md');
  assert.equal(nested.meta, '/sites/S/drives/D/root:/shared/projects/x.md');
  assert.equal(nested.content, '/sites/S/drives/D/root:/shared/projects/x.md:/content');
  assert.equal(nested.child, '/sites/S/drives/D/root:/shared/projects/x.md:/children');
});

test('_addr: id-anchors resolve against the member\'s own OneDrive (/me/drive)', () => {
  const a = makeAdapter();
  const bare = a._addr('id:01ABCID');
  assert.equal(bare.meta, '/me/drive/items/01ABCID');
  assert.equal(bare.content, '/me/drive/items/01ABCID/content');

  const rel = a._addr('id:01ABCID/Agent-Index-Private/note.md');
  assert.equal(rel.meta, '/me/drive/items/01ABCID:/Agent-Index-Private/note.md');
  assert.equal(rel.content, '/me/drive/items/01ABCID:/Agent-Index-Private/note.md:/content');
  assert.equal(rel.child, '/me/drive/items/01ABCID:/Agent-Index-Private/note.md:/children');
});

test('_addr: cross-drive anchors route to /drives/{driveId} (crossdriveread, C.1.3)', () => {
  const a = makeAdapter();
  // id:{driveId}:{itemId} — owner's drive, bare item
  const bare = a._addr('id:bDRIVE!ZZ:01ITEMID');
  assert.equal(bare.meta, '/drives/bDRIVE!ZZ/items/01ITEMID');
  assert.equal(bare.content, '/drives/bDRIVE!ZZ/items/01ITEMID/content');
  assert.equal(bare.child, '/drives/bDRIVE!ZZ/items/01ITEMID/children');
  // id:{driveId}:{itemId}/rel — a doc inside a shared folder on the owner's drive
  const rel = a._addr('id:bDRIVE!ZZ:01ITEMID/doc.md');
  assert.equal(rel.meta, '/drives/bDRIVE!ZZ/items/01ITEMID:/doc.md');
  assert.equal(rel.content, '/drives/bDRIVE!ZZ/items/01ITEMID:/doc.md:/content');
  // a bare (own-drive) anchor is unchanged — backward compatible
  assert.equal(a._addr('id:01ITEMID').meta, '/me/drive/items/01ITEMID');
});

test('_parseAnchor + _driveBaseFor: qualified vs bare; cross-drive is not own-drive', () => {
  const a = makeAdapter();
  assert.deepEqual(a._parseAnchor('id:01ITEMID/x/y.md'), { driveId: null, id: '01ITEMID', rel: 'x/y.md' });
  assert.deepEqual(a._parseAnchor('id:bDRV:01ITEMID/x/y.md'), { driveId: 'bDRV', id: '01ITEMID', rel: 'x/y.md' });
  assert.equal(a._driveBaseFor('id:01ITEMID'), '/me/drive');
  assert.equal(a._driveBaseFor('id:bDRV:01ITEMID'), '/drives/bDRV');
  assert.equal(a._isOwnDrive('id:01ITEMID'), true);          // bare = own drive
  assert.equal(a._isOwnDrive('id:bDRV:01ITEMID'), false);    // cross-drive = not own drive
});

test('_driveBase: falls back from site+drive to drive to /me/drive', () => {
  assert.equal(makeAdapter({ site_id: 'S', drive_id: 'D' })._driveBase(), '/sites/S/drives/D');
  assert.equal(makeAdapter({ drive_id: 'D' })._driveBase(), '/drives/D');
  assert.equal(makeAdapter({})._driveBase(), '/me/drive');
});

test('path helpers: absolute', () => {
  const a = makeAdapter();
  assert.equal(a._normalizePath('/a//b/'), '/a/b');
  assert.equal(a._parentPath('/a/b/c.md'), '/a/b');
  assert.equal(a._parentPath('/a'), '/');
  assert.equal(a._fileName('/a/b/c.md'), 'c.md');
});

test('path helpers: id-anchor aware', () => {
  const a = makeAdapter();
  assert.equal(a._normalizePath('id:XID/a//b/'), 'id:XID/a/b');
  assert.equal(a._parentPath('id:XID/a/b/c.md'), 'id:XID/a/b');
  assert.equal(a._parentPath('id:XID/a'), 'id:XID');
  assert.equal(a._parentPath('id:XID'), 'id:XID'); // bare anchor is its own root
  assert.equal(a._fileName('id:XID/a/b/c.md'), 'c.md');
});

test('initialize: rejects a client_secret (public client only)', async () => {
  const a = new OneDriveAdapter();
  await assert.rejects(
    () => a.initialize({ tenant_id: 't', client_id: 'c', client_secret: 'oops' }, '/tmp/creds'),
    /public client/i
  );
});

test('ops require auth (no tokens -> NOT_AUTHENTICATED)', async () => {
  const a = makeAdapter();
  a.tokens = null;
  await assert.rejects(() => a.read('/x'), /Not authenticated/i);
});

test('ACL ops are implemented (Release B) — they require auth, not NOT_IMPLEMENTED', async () => {
  const a = makeAdapter();
  a.tokens = null;
  // share/unshare/getPermissions/search now go through _ensureAuth first, so
  // with no tokens they fail NOT_AUTHENTICATED — proving they're implemented,
  // not stubbed to "not implemented".
  await assert.rejects(() => a.share('/x', 'u@e.com', 'reader'), /Not authenticated/i);
  await assert.rejects(() => a.unshare('/x', 'u@e.com'), /Not authenticated/i);
  await assert.rejects(() => a.getPermissions('/x'), /Not authenticated/i);
  await assert.rejects(() => a.search({ scope: '/' }), /Not authenticated/i);
});

test('transferOwnership is unsupported on onedrive (NOT_IMPLEMENTED)', async () => {
  const a = makeAdapter();
  await assert.rejects(() => a.transferOwnership('/x', 'u@e.com'), /not implemented/i);
});

test('role mapping: AIFS <-> Graph (additive; commenter->read; writer/owner/full-control->writer)', () => {
  const a = makeAdapter();
  assert.deepEqual(a._aifsRoleToGraphRoles('reader'), ['read']);
  assert.deepEqual(a._aifsRoleToGraphRoles('commenter'), ['read']);
  assert.deepEqual(a._aifsRoleToGraphRoles('writer'), ['write']);
  assert.throws(() => a._aifsRoleToGraphRoles('owner'), /not accepted/i);
  assert.equal(a._graphRolesToAifs(['write']), 'writer');
  assert.equal(a._graphRolesToAifs(['owner']), 'writer');
  assert.equal(a._graphRolesToAifs(['sp.full control']), 'writer');
  assert.equal(a._graphRolesToAifs(['read']), 'reader');
});

test('permission subject extraction + case-insensitive match across Graph identity shapes', () => {
  const a = makeAdapter();
  const pUser = { roles: ['read'], grantedToV2: { user: { email: 'A@e.com', id: 'uid1' } } };
  assert.equal(a._permSubject(pUser), 'A@e.com');
  assert.ok(a._permMatchesSubject(pUser, 'a@e.com'));

  const pGroup = { roles: ['write'], grantedToV2: { siteGroup: { loginName: 'Members', id: 'g1' } } };
  assert.equal(a._permSubject(pGroup), 'Members');
  assert.ok(a._permMatchesSubject(pGroup, 'g1'));

  const pMulti = { roles: ['read'], grantedToIdentitiesV2: [{ user: { email: 'X@e.com' } }, { user: { email: 'Y@e.com' } }] };
  assert.match(a._permSubject(pMulti), /X@e\.com/);
  assert.ok(a._permMatchesSubject(pMulti, 'y@e.com'));

  assert.equal(a._permSubject({ roles: ['read'], link: { scope: 'anonymous' } }), 'link:anonymous');
});

// The PKCE / sign-in tests (startAuth before 2.9.0) are in onedrive-signin.test.js.

test('resolveIdentity: requires auth, rejects empty ref', async () => {
  const a = makeAdapter();
  a.tokens = null;
  await assert.rejects(() => a.resolveIdentity('x@e.com'), /Not authenticated/i);
  a.tokens = { access_token: 't', expires_at: Date.now() + 3600_000 };
  await assert.rejects(() => a.resolveIdentity(''), /INVALID_SUBJECT|not a valid identity/i);
});

test('resolveIdentity: a 403 (no directory-read permission) surfaces ACCESS_DENIED, NOT INVALID_SUBJECT (identityperm/errormask)', async () => {
  const a = makeAdapter();
  a.tokens = { access_token: 't', expires_at: Date.now() + 3600_000 };
  // Both the direct GET and the $filter come back 403 Authorization_RequestDenied
  // — the app lacks User.Read.All. The user may well exist; this must NOT be
  // reported as "no matching user".
  a._graph = async () => {
    const e = new Error('Insufficient privileges to complete the operation.');
    e.status = 403;
    e.body = { error: { code: 'Authorization_RequestDenied', message: 'Insufficient privileges to complete the operation.' } };
    throw e;
  };
  await assert.rejects(
    () => a.resolveIdentity('testproduction@AgentIndex.onmicrosoft.com'),
    (err) => {
      assert.equal(err.code, 'ACCESS_DENIED', 'must be ACCESS_DENIED, not INVALID_SUBJECT');
      assert.match(err.message, /User\.Read\.All/);
      assert.match(err.message, /admin consent|re-authenticate/i);
      assert.doesNotMatch(err.message, /no matching user/i);
      return true;
    }
  );
});

test('resolveIdentity: a genuine empty result (200, no match) is INVALID_SUBJECT', async () => {
  const a = makeAdapter();
  a.tokens = { access_token: 't', expires_at: Date.now() + 3600_000 };
  // Direct GET returns a body with no id; $filter returns an empty value[] — a
  // real "this user does not exist" outcome, distinct from the 403 above.
  a._graph = async (url) => ({
    status: 200,
    json: async () => (/\$filter=/.test(url) ? { value: [] } : {}),
  });
  await assert.rejects(
    () => a.resolveIdentity('ghost@AgentIndex.onmicrosoft.com'),
    (err) => { assert.equal(err.code, 'INVALID_SUBJECT'); return true; }
  );
});

test('_handlePermissionError: generic sharingFailed is classified as unresolvable subject (not transient)', () => {
  const a = makeAdapter();
  const err = { status: 400, body: { error: { message: 'sharingFailed: There was a problem sharing, please try again later.' } } };
  assert.throws(() => a._handlePermissionError(err, '/x', 'who@e.com', 'reader'), /INVALID_SUBJECT|not a valid identity/i);
});

test('NotProvisionedError carries NOT_PROVISIONED + needs_provision flag', () => {
  const e = new NotProvisionedError('OneDrive not set up');
  assert.equal(e.code, 'NOT_PROVISIONED');
  assert.equal(e.details.needs_provision, true);
  const r = e.toResponse();
  assert.equal(r.error, 'NOT_PROVISIONED');
  assert.equal(r.needs_provision, true);
});

test('_isOwnDrive: id-anchors and no-site/drive configs are own-drive; SharePoint paths are not', () => {
  const sp = makeAdapter({ site_id: 'S', drive_id: 'D' });
  assert.equal(sp._isOwnDrive('id:XID/foo'), true);     // member space, always /me/drive
  assert.equal(sp._isOwnDrive('/shared/x.md'), false);  // configured SharePoint org root
  const od = makeAdapter({});                            // no site/drive -> default /me/drive
  assert.equal(od._isOwnDrive('/anything'), true);
});

test('resolveSite rejects a non-URL / pathless URL before any network call', async () => {
  const a = makeAdapter();
  a.tokens = { access_token: 't', expires_at: Date.now() + 3600_000 }; // pass _ensureAuth
  await assert.rejects(() => a.resolveSite('not-a-url'), /invalid site URL/i);
  await assert.rejects(() => a.resolveSite('https://contoso.sharepoint.com/'), /\/sites\/<name>/);
});

// ─── 4.0.1 fix pass: findings 72 (external share), 73 (inherited_from), 63 (bare-id fallback) ──

const AUTHED = { access_token: 't', expires_at: Date.now() + 3600_000 };

/** Mock _graph: routes(url, opts) returns { status, body } or throws an err-shaped object. Records calls. */
function mockGraph(a, routes) {
  const calls = [];
  a._graph = async (url, opts = {}) => {
    calls.push({ url, opts });
    const r = await routes(url, opts);
    if (r?.throw) {
      const e = new Error(r.throw.message || 'Graph API error');
      e.status = r.throw.status;
      e.body = { error: { code: r.throw.code, message: r.throw.message } };
      throw e;
    }
    if (r.status === 404 && !opts.allowNotFound) {
      const e = new Error('Not found'); e.status = 404;
      e.body = { error: { code: 'itemNotFound', message: 'The resource could not be found.' } };
      throw e;
    }
    return { status: r.status ?? 200, json: async () => r.body ?? {} };
  };
  return calls;
}

const ORG = { value: [{ verifiedDomains: [{ name: 'AgentIndex.onmicrosoft.com' }, { name: 'agent-index.ai' }] }] };

function shareRoutes(inviteResult) {
  return (url) => {
    if (url.startsWith('/organization')) return { body: ORG };
    if (url.includes('/invite')) return inviteResult;
    if (url.includes('root:/shared/doc.md')) return { body: { id: 'ITEM1' } };
    return { status: 404 };
  };
}

test('share (finding 72): tenant user -> invite with sendInvitation:false', async () => {
  const a = makeAdapter(); a.tokens = AUTHED;
  const calls = mockGraph(a, shareRoutes({ body: { value: [{ id: 'P1' }] } }));
  const r = await a.share('/shared/doc.md', 'three@agent-index.ai', 'reader');
  const invite = calls.find((c) => c.url.includes('/invite'));
  const body = JSON.parse(invite.opts.body);
  assert.equal(invite.url, '/sites/S/drives/D/items/ITEM1/invite');
  assert.equal(body.sendInvitation, false);
  assert.equal(body.requireSignIn, true);
  assert.deepEqual(body.recipients, [{ email: 'three@agent-index.ai' }]);
  assert.equal(r.external, false);
  assert.equal(r.permission_id, 'P1');
});

test('share (finding 72): external email -> invite with sendInvitation:true', async () => {
  const a = makeAdapter(); a.tokens = AUTHED;
  const calls = mockGraph(a, shareRoutes({ body: { value: [{ id: 'P2' }] } }));
  const r = await a.share('/shared/doc.md', 'bilsalak@gmail.com', 'reader');
  const body = JSON.parse(calls.find((c) => c.url.includes('/invite')).opts.body);
  assert.equal(body.sendInvitation, true);
  assert.equal(body.requireSignIn, true);
  assert.equal(r.external, true);
  assert.equal(r.invitation_sent, true);
});

test('share (finding 72): external email, domains unreadable, resolver finds no user -> external', async () => {
  const a = makeAdapter(); a.tokens = AUTHED;
  const calls = mockGraph(a, (url) => {
    if (url.startsWith('/organization')) return { throw: { status: 403, code: 'Authorization_RequestDenied', message: 'denied' } };
    if (url.startsWith('/users/')) return { status: 404 };
    if (url.startsWith('/users?')) return { body: { value: [] } };
    return shareRoutes({ body: { value: [{ id: 'P3' }] } })(url);
  });
  await a.share('/shared/doc.md', 'someone@outside.example', 'reader');
  const body = JSON.parse(calls.find((c) => c.url.includes('/invite')).opts.body);
  assert.equal(body.sendInvitation, true);
});

test('share (finding 72): external blocked by policy -> EXTERNAL_SHARE_BLOCKED with Graph reason', async () => {
  const a = makeAdapter(); a.tokens = AUTHED;
  const graphMsg = 'Sharing with external users is not allowed by your organization.';
  mockGraph(a, shareRoutes({ throw: { status: 403, code: 'accessDenied', message: graphMsg } }));
  await assert.rejects(
    () => a.share('/shared/doc.md', 'bilsalak@gmail.com', 'reader'),
    (err) => {
      assert.equal(err.code, 'EXTERNAL_SHARE_BLOCKED');
      assert.match(err.message, /sharing settings don't allow sharing with people outside the organization/);
      assert.doesNotMatch(err.message, /not a valid identity/i);
      const resp = err.toResponse();
      assert.equal(resp.error, 'EXTERNAL_SHARE_BLOCKED');
      assert.equal(resp.reason, graphMsg);
      assert.equal(resp.graph_status, 403);
      assert.equal(resp.graph_code, 'accessDenied');
      assert.equal(resp.policy_inferred, false);
      return true;
    }
  );
});

test('share (finding 72): external + generic sharingFailed is NOT reported as an invalid identity', async () => {
  const a = makeAdapter(); a.tokens = AUTHED;
  mockGraph(a, shareRoutes({ throw: { status: 400, code: 'invalidRequest', message: 'sharingFailed: There was a problem sharing.' } }));
  await assert.rejects(() => a.share('/shared/doc.md', 'bilsalak@gmail.com', 'reader'),
    (err) => { assert.equal(err.code, 'EXTERNAL_SHARE_BLOCKED'); return true; });
});

test('share (finding 84): external + generic sharingFailed -> EXTERNAL_SHARE_BLOCKED with policy_inferred and Graph reason', async () => {
  const a = makeAdapter(); a.tokens = AUTHED;
  const graphMsg = 'There was a problem sharing, please try again later.';
  mockGraph(a, shareRoutes({ throw: { status: 400, code: 'sharingFailed', message: graphMsg } }));
  await assert.rejects(() => a.share('/shared/doc.md', 'bilsalak@gmail.com', 'reader'),
    (err) => {
      assert.equal(err.code, 'EXTERNAL_SHARE_BLOCKED');
      assert.match(err.message, /usually the tenant's external-sharing setting/);
      assert.doesNotMatch(err.message, /sharing settings don't allow/);
      const resp = err.toResponse();
      assert.equal(resp.policy_inferred, true);
      assert.equal(resp.reason, graphMsg);
      assert.equal(resp.graph_status, 400);
      assert.equal(resp.graph_code, 'sharingFailed');
      return true;
    });
});

test('share (finding 72): tenant user that does not resolve -> INVALID_SUBJECT with Graph detail', async () => {
  const a = makeAdapter(); a.tokens = AUTHED;
  mockGraph(a, shareRoutes({ throw: { status: 400, code: 'invalidRequest', message: 'One or more users could not be found.' } }));
  await assert.rejects(() => a.share('/shared/doc.md', 'ghost@agent-index.ai', 'reader'),
    (err) => {
      assert.equal(err.code, 'INVALID_SUBJECT');
      assert.match(err.details.reason, /Graph 400 invalidRequest: One or more users could not be found/);
      return true;
    });
});

test('share (finding 72): malformed email -> INVALID_SUBJECT before any Graph call', async () => {
  const a = makeAdapter(); a.tokens = AUTHED;
  const calls = mockGraph(a, () => ({ status: 404 }));
  await assert.rejects(() => a.share('/shared/doc.md', 'not an@email', 'reader'),
    (err) => { assert.equal(err.code, 'INVALID_SUBJECT'); assert.match(err.message, /malformed/); return true; });
  assert.equal(calls.length, 0);
});

test('_handlePermissionError (finding 72): other errors keep BACKEND_ERROR but carry Graph status + code + message', () => {
  const a = makeAdapter();
  const err = { status: 500, body: { error: { code: 'generalException', message: 'Boom.' } } };
  assert.throws(() => a._handlePermissionError(err, '/x', 'u@agent-index.ai', 'reader'),
    (e) => { assert.equal(e.code, 'BACKEND_ERROR'); assert.match(e.message, /500 generalException: Boom\./); return true; });
});

test('getPermissions (finding 73): inherited_from populated from inheritedFrom; null when Graph omits it', async () => {
  const a = makeAdapter(); a.tokens = AUTHED;
  a.pathCache.set('/shared', { id: 'PARENT', type: 'directory' });
  mockGraph(a, (url) => {
    if (url.includes('root:/shared/new')) return { body: { id: 'NEW', folder: {} } };
    if (url.endsWith('/items/NEW/permissions')) return { body: { value: [
      { id: 'p1', roles: ['write'], grantedToV2: { siteGroup: { loginName: 'Members' } }, inheritedFrom: { id: 'PARENT', driveId: 'D' } },
      { id: 'p2', roles: ['read'], grantedToV2: { user: { email: 'x@e.com' } }, inheritedFrom: { driveId: 'D', path: '/drives/D/root:/shared/sub' } },
      { id: 'p3', roles: ['read'], grantedToV2: { user: { email: 'y@e.com' } }, inheritedFrom: { driveId: 'OTHER', id: 'ZZ' } },
      { id: 'p4', roles: ['read'], grantedToV2: { user: { email: 'z@e.com' } } },
    ] } };
    return { status: 404 };
  });
  const { permissions } = await a.getPermissions('/shared/new');
  const by = Object.fromEntries(permissions.map((p) => [p.permission_id, p]));
  assert.equal(by.p1.inherited_from, '/shared');
  assert.equal(by.p2.inherited_from, '/shared/sub');
  assert.equal(by.p3.inherited_from, 'id:OTHER:ZZ');
  assert.equal(by.p4.inherited_from, null);
  assert.equal(by.p1.role, 'writer');
  assert.equal(by.p1.subject, 'Members');
  // 2.9.0 listing version 2: inherited is true or null (Graph omitting inheritedFrom proves nothing)
  assert.equal(by.p1.inherited, true);
  assert.equal(by.p4.inherited, null);
  const direct = await a.getPermissions('/shared/new', { includeInherited: false });
  assert.deepEqual(direct.permissions.map((p) => p.permission_id), ['p4']);
});

test('bare id anchor (finding 63): found on /me/drive -> no retry, stays on /me/drive', async () => {
  const a = makeAdapter(); a.tokens = AUTHED; a._ownDriveOk = true;
  const calls = mockGraph(a, (url) => {
    if (url === '/me/drive/items/OWN?$select=id') return { body: { id: 'OWN' } };
    if (url.startsWith('/me/drive/items/OWN')) return { body: { id: 'OWN', parentReference: { driveId: 'ME' }, size: 3 } };
    return { status: 404 };
  });
  const s = await a.stat('id:OWN');
  assert.equal(s.drive_id, 'ME');
  assert.ok(calls.every((c) => c.url.startsWith('/me/drive')), 'never touched the site drive');
  assert.equal(a._driveBaseFor('id:OWN'), '/me/drive');
});

test('bare id anchor (finding 63): 404 on /me/drive -> retried once on configured site drive', async () => {
  const a = makeAdapter(); a.tokens = AUTHED;
  const calls = mockGraph(a, (url) => {
    if (url.startsWith('/me/drive')) return { status: 404 };
    if (url === '/sites/S/drives/D/items/ORGCFG?$select=id') return { body: { id: 'ORGCFG' } };
    if (url.startsWith('/sites/S/drives/D/items/ORGCFG?')) return { body: { id: 'ORGCFG', parentReference: { driveId: 'D' }, size: 10 } };
    if (url === '/sites/S/drives/D/items/ORGCFG/content') return { body: {} };
    return { status: 404 };
  });
  const s = await a.stat('id:ORGCFG');
  assert.equal(s.id, 'ORGCFG');
  assert.equal(s.drive_id, 'D', 'drive_id is the drive it was actually found on');
  assert.equal(a._driveBaseFor('id:ORGCFG/sub/x.md'), '/sites/S/drives/D');
  assert.equal(a._isOwnDrive('id:ORGCFG'), false);
  assert.equal(calls.filter((c) => c.url.startsWith('/me/drive/items/ORGCFG')).length, 1, 'one own-drive probe');
  // later ops reuse the pin (no further probes) and address the site drive
  // (2.9.0: the listing also reads the item's parent, on the same drive)
  const perms = mockGraph(a, (url) => (url === '/sites/S/drives/D/items/ORGCFG/permissions' ? { body: { value: [] } } : { status: 404 }));
  a.pathCache.set('id:ORGCFG', { id: 'ORGCFG', type: 'file' });
  await a.getPermissions('id:ORGCFG');
  assert.equal(perms.filter((c) => c.url === '/sites/S/drives/D/items/ORGCFG/permissions').length, 1);
  assert.ok(perms.every((c) => c.url.startsWith('/sites/S/drives/D/items/ORGCFG')), 'no own-drive probe, site drive only');
});

test('bare id anchor (finding 63): no configured drive -> no fallback probe', async () => {
  const a = makeAdapter({ tenant_id: 't', client_id: 'c' }); a.tokens = AUTHED;
  const calls = mockGraph(a, () => ({ status: 404 }));
  await a._resolveAnchorDrive('id:X');
  assert.equal(calls.length, 0);
  assert.equal(a._driveBaseFor('id:X'), '/me/drive');
});

test('drive-qualified anchor (finding 63): unchanged, no probes', async () => {
  const a = makeAdapter(); a.tokens = AUTHED;
  const calls = mockGraph(a, () => ({ status: 404 }));
  await a._resolveAnchorDrive('id:bDRV:01ITEM/doc.md');
  assert.equal(calls.length, 0);
  assert.equal(a._addr('id:bDRV:01ITEM/doc.md').meta, '/drives/bDRV/items/01ITEM:/doc.md');
  // absolute paths never fall back to /me/drive
  assert.equal(a._driveBaseFor('/shared/x.md'), '/sites/S/drives/D');
});

test('bare id anchor (finding 63, review): id:root never falls back to the site drive (unprovisioned own drive)', async () => {
  const a = makeAdapter(); a.tokens = AUTHED;
  const calls = mockGraph(a, () => ({ status: 404 }));
  await a._resolveAnchorDrive('id:root/Agent-Index-Private-x');
  assert.equal(calls.length, 0, 'no probes for drive-relative aliases');
  assert.equal(a._driveBaseFor('id:root/Agent-Index-Private-x'), '/me/drive');
  assert.equal(a._isOwnDrive('id:root/Agent-Index-Private-x'), true, 'own-drive guard still applies');
  await assert.rejects(() => a.exists('id:root/Agent-Index-Private-x'),
    (err) => { assert.equal(err.code, 'NOT_PROVISIONED'); return true; });
});

test('share (finding 72, review): external + plain 403 accessDenied without policy wording -> ACCESS_DENIED, not EXTERNAL_SHARE_BLOCKED', async () => {
  const a = makeAdapter(); a.tokens = AUTHED;
  mockGraph(a, shareRoutes({ throw: { status: 403, code: 'accessDenied', message: 'Access denied.' } }));
  await assert.rejects(() => a.share('/shared/doc.md', 'bilsalak@gmail.com', 'reader'),
    (err) => { assert.equal(err.code, 'ACCESS_DENIED'); return true; });
});

// CI-018 follow-up: aifs_get_permissions honours include_inherited.
function permAdapter() {
  const a = makeAdapter();
  a._ensureAuth = async () => {};
  a._resolveItemId = async () => 'ITEM';
  a._graphCollect = async () => [
    { id: 'p-direct', roles: ['read'], grantedToV2: { user: { email: 'direct@example.com' } } },
    { id: 'p-inherited', roles: ['write'], grantedToV2: { user: { email: 'folder@example.com' } }, inheritedFrom: { id: 'PARENT', path: '/drive/root:/Parent' } },
  ];
  return a;
}

test('getPermissions: includeInherited false returns only grants on the item itself', async () => {
  const ids = async (opts) => (await permAdapter().getPermissions('/x', opts)).permissions.map((p) => p.permission_id);
  assert.deepEqual(await ids({ includeInherited: false }), ['p-direct']);
  assert.deepEqual(await ids({ includeInherited: true }), ['p-direct', 'p-inherited']);
  assert.deepEqual(await ids({}), ['p-direct', 'p-inherited'], 'default stays "include inherited"');
});

test('exec: aifs_get_permissions passes include_inherited through to getPermissions', async () => {
  const src = await readFile(new URL('../exec.mjs', import.meta.url), 'utf8');
  const start = src.indexOf("case 'aifs_get_permissions'");
  const block = src.slice(start, src.indexOf('case ', start + 10));
  assert.match(block, /hasOwnProperty\.call\(args,\s*'include_inherited'\)/);
  assert.match(block, /options\.includeInherited\s*=\s*args\.include_inherited/);
  assert.match(block, /getPermissions\(args\.path,\s*options\)/);
});

// ─── Credential-store lock and rejected-sign-in detection (bug 20261118-68dff8bf-143550-c1a2) ───

import { credLockIsBreakable, CRED_PROC_NONCE, CredentialLockBusyError } from './onedrive.js';
import { writeFile as _wf } from 'node:fs/promises';

async function credFixture(tokens) {
  const dir = await mkdtemp(path.join(os.tmpdir(), 'od-cred-'));
  await _wf(path.join(dir, 'onedrive.json'), JSON.stringify(tokens));
  return dir;
}
async function adapterOn(dir) {
  const a = new OneDriveAdapter();
  await a.initialize({ tenant_id: 't', client_id: 'c', site_id: 'S', drive_id: 'D' }, dir);
  return a;
}
// Fake Microsoft token endpoint: each refresh token works once (it rotates), like Microsoft's.
function rotatingTokenServer() {
  const spent = new Set(); let n = 1; let calls = 0;
  const fake = async (url, opts) => {
    calls++;
    const rt = new URLSearchParams(opts.body).get('refresh_token');
    await new Promise((r) => setTimeout(r, 50)); // a slow network makes the race real
    if (spent.has(rt)) return { ok: false, json: async () => ({ error: 'invalid_grant', error_description: 'AADSTS70000: grant used' }) };
    spent.add(rt); n++;
    return { ok: true, json: async () => ({ access_token: `a${n}`, refresh_token: `r${n}`, expires_in: 3600 }) };
  };
  return { fake, calls: () => calls };
}

test('credential lock (bug c1a2): two refreshes at once spend the refresh token once, and both end signed in', async () => {
  const dir = await credFixture({ access_token: 'a1', refresh_token: 'r1', expires_at: Date.now() - 1000 });
  const srv = rotatingTokenServer(); const real = globalThis.fetch; globalThis.fetch = srv.fake;
  try {
    const [x, y] = [await adapterOn(dir), await adapterOn(dir)];
    await Promise.all([x._refreshToken(), y._refreshToken()]);
    assert.equal(srv.calls(), 1, 'the second process must reuse the first one\'s refresh, not spend r1 again');
    assert.equal(x.tokens.refresh_token, 'r2'); assert.equal(y.tokens.refresh_token, 'r2');
    assert.equal(JSON.parse(await readFile(path.join(dir, 'onedrive.json'), 'utf-8')).refresh_token, 'r2');
    const lock = JSON.parse(await readFile(path.join(dir, 'onedrive.json.lock'), 'utf-8'));
    assert.equal(lock.released, true, 'the lock is released afterwards');
  } finally { globalThis.fetch = real; await rm(dir, { recursive: true, force: true }); }
});

test('rejected sign-in (bug c1a2): invalid_grant is NOT_AUTHENTICATED with reason expired and a plain message', async () => {
  const dir = await credFixture({ access_token: 'a1', refresh_token: 'stale', expires_at: Date.now() - 1000 });
  const real = globalThis.fetch;
  globalThis.fetch = async () => ({ ok: false, json: async () => ({ error: 'invalid_grant', error_codes: [70000] }) });
  try {
    const a = await adapterOn(dir);
    await assert.rejects(() => a._refreshToken(), (e) => e.code === 'NOT_AUTHENTICATED' && e.details.reason === 'expired'
      && e.details.needs_auth === true && /probably\s+replaced/.test(e.message) && /sign in again/i.test(e.message)
      && /Never copy your sign-in/.test(e.message) && /AADSTS70000/.test(e.details.refresh_detail));
    const st = await a.getAuthStatus();
    assert.equal(st.authenticated, false); assert.equal(st.reason, 'expired'); assert.match(st.detail, /Sign in again/);
  } finally { globalThis.fetch = real; await rm(dir, { recursive: true, force: true }); }
});

test('refresh skip (bug c1a2 review): refreshes when the token on disk is the one this process held; skips only for a different valid token', async () => {
  const valid = Date.now() + 3600_000;
  const srv = rotatingTokenServer(); const real = globalThis.fetch; globalThis.fetch = srv.fake;
  const dir = await credFixture({ access_token: 'a1', refresh_token: 'r1', expires_at: valid });
  try {
    const a = await adapterOn(dir); // holds a1, which is also what is on disk (e.g. rejected with a 401)
    await a._refreshToken();
    assert.equal(srv.calls(), 1, 'the same token on disk must not count as "someone else refreshed"');
    assert.notEqual(a.tokens.access_token, 'a1');
    // Another process saved a different, valid token while we waited: use it, no new refresh.
    const b = await adapterOn(dir); b.tokens = { ...b.tokens, access_token: 'old-held' };
    await b._refreshToken();
    assert.equal(srv.calls(), 1); assert.equal(b.tokens.access_token, a.tokens.access_token);
  } finally { globalThis.fetch = real; await rm(dir, { recursive: true, force: true }); }
});

test('lock busy (bug c1a2 review): a lock timeout is credential_lock_busy with needs_auth false, never expired', async () => {
  const dir = await credFixture({ access_token: 'a1', refresh_token: 'r1', expires_at: Date.now() - 1000 });
  const real = globalThis.fetch; let calls = 0; globalThis.fetch = async () => { calls++; return { ok: false, json: async () => ({}) }; };
  try {
    // A live, fresh lock held by this process's own nonce: not breakable.
    await _wf(path.join(dir, 'onedrive.json.lock'), JSON.stringify({ pid: process.pid, nonce: CRED_PROC_NONCE, ticket: 'x', ts: Date.now() }));
    const a = await adapterOn(dir); a._credLockTimeoutMs = 400;
    const st = await a.getAuthStatus();
    assert.equal(st.authenticated, false); assert.equal(st.reason, 'credential_lock_busy'); assert.equal(st.needs_auth, false);
    assert.match(st.detail, /do not need to sign in again/); assert.equal(calls, 0, 'no refresh without the lock');
    // An empty lock file that was just written (a claim in progress) is not taken over either.
    await _wf(path.join(dir, 'onedrive.json.lock'), '');
    await assert.rejects(() => a._refreshToken(), (e) => e instanceof CredentialLockBusyError);
    assert.equal(calls, 0);
  } finally { globalThis.fetch = real; await rm(dir, { recursive: true, force: true }); }
});

// Real separate processes (each with its own PID and nonce) racing for a lock that already exists as
// "released" - the case where the old takeover could let two processes in (Bill's review).
import { spawn } from 'node:child_process';
import { createServer } from 'node:http';
import { pathToFileURL, fileURLToPath } from 'node:url';

for (const N of [3, 5]) {
  test(`credential lock (bug c1a2 review): ${N} processes on an existing released lock refresh exactly once and all end signed in`, async () => {
    const dir = await credFixture({ access_token: 'a1', refresh_token: 'r1', expires_at: Date.now() - 1000 });
    await _wf(path.join(dir, 'onedrive.json.lock'), JSON.stringify({ pid: 1, nonce: 'gone', ts: Date.now(), released: true }));
    const spent = new Set(); let n = 1; let calls = 0;
    const server = createServer((req, res) => {
      let body = ''; req.on('data', (c) => { body += c; });
      req.on('end', () => setTimeout(() => {
        calls++; const rt = new URLSearchParams(body).get('refresh_token');
        res.setHeader('content-type', 'application/json');
        if (spent.has(rt)) { res.statusCode = 400; res.end(JSON.stringify({ error: 'invalid_grant' })); return; }
        spent.add(rt); n++; res.end(JSON.stringify({ access_token: `a${n}`, refresh_token: `r${n}`, expires_in: 3600 }));
      }, 80));
    });
    await new Promise((r) => server.listen(0, '127.0.0.1', r));
    const port = server.address().port;
    const adapterUrl = pathToFileURL(path.join(path.dirname(fileURLToPath(import.meta.url)), 'onedrive.js')).href;
    const child = path.join(dir, 'child.mjs');
    await _wf(child, `
      const { OneDriveAdapter } = await import(${JSON.stringify(adapterUrl)});
      const realFetch = globalThis.fetch;
      globalThis.fetch = (url, opts) => String(url).includes('/oauth2/v2.0/token')
        ? realFetch('http://127.0.0.1:${port}/token', opts) : realFetch(url, opts);
      const a = new OneDriveAdapter();
      await a.initialize({ tenant_id: 't', client_id: 'c', site_id: 'S', drive_id: 'D' }, ${JSON.stringify(dir)});
      const start = Number(process.argv[2]); await new Promise((r) => setTimeout(r, Math.max(0, start - Date.now())));
      try { await a._refreshToken(); console.log(JSON.stringify({ ok: true, rt: a.tokens.refresh_token })); }
      catch (e) { console.log(JSON.stringify({ ok: false, err: e.message })); }
    `);
    try {
      const start = Date.now() + 1500;
      const results = await Promise.all(Array.from({ length: N }, () => new Promise((resolve) => {
        const p = spawn(process.execPath, [child, String(start)]); let out = '';
        p.stdout.on('data', (d) => { out += d; }); p.on('close', () => resolve(JSON.parse(out.trim().split('\n').pop())));
      })));
      assert.equal(calls, 1, `exactly one refresh across ${N} processes (got ${calls})`);
      for (const r of results) { assert.equal(r.ok, true, r.err); assert.equal(r.rt, 'r2'); }
      assert.equal(JSON.parse(await readFile(path.join(dir, 'onedrive.json'), 'utf-8')).refresh_token, 'r2');
      assert.equal(JSON.parse(await readFile(path.join(dir, 'onedrive.json.lock'), 'utf-8')).released, true);
    } finally { server.close(); await rm(dir, { recursive: true, force: true }); }
  });
}

test('credential lock (bug c1a2): released, dead-PID and stale locks can be taken over; a live fresh one cannot', () => {
  const now = Date.now();
  assert.equal(credLockIsBreakable({ released: true }, now), true);
  assert.equal(credLockIsBreakable({ pid: 2 ** 22 + 12345, nonce: 'x', ts: now }, now), true, 'dead pid');
  assert.equal(credLockIsBreakable({ pid: process.pid, nonce: 'other', ts: now }, now), true, 'our pid, another process\'s nonce');
  assert.equal(credLockIsBreakable({ pid: process.pid, nonce: CRED_PROC_NONCE, ts: now - 60_000 }, now), true, 'stale');
  assert.equal(credLockIsBreakable({ pid: process.pid, nonce: CRED_PROC_NONCE, ts: now }, now), false, 'live and fresh');
});

// ─── 2.9.0 OD1: refresh-failure classification (core 4.3.0 part A §4.2-§4.3) ───

import { chmod } from 'node:fs/promises';

const IS_ROOT = typeof process.getuid === 'function' && process.getuid() === 0;
// A folder's mode can't make it read-only on Windows (only files honour the read-only attribute).
const NO_FOLDER_MODES = IS_ROOT ? 'root ignores file modes' : (process.platform === 'win32' && 'Windows ignores folder modes');
const EXPIRED = () => ({ access_token: 'a1', refresh_token: 'r1', expires_at: Date.now() - 1000 });

/** Run fn with globalThis.fetch replaced; always restored. */
async function withFetch(fake, fn) {
  const real = globalThis.fetch; globalThis.fetch = fake;
  try { return await fn(); } finally { globalThis.fetch = real; }
}
const tokenResponse = (status, body) => async () => ({ ok: status >= 200 && status < 300, status, statusText: `HTTP ${status}`, json: async () => body });

async function statusWith(fake) {
  const dir = await credFixture(EXPIRED());
  try {
    return await withFetch(fake, async () => (await adapterOn(dir)).getAuthStatus());
  } finally { await rm(dir, { recursive: true, force: true }); }
}

test('OD1: a thrown fetch error with cause ENOTFOUND is network_error, needs_auth false', async () => {
  const st = await statusWith(async () => { throw new TypeError('fetch failed', { cause: { code: 'ENOTFOUND' } }); });
  assert.equal(st.authenticated, false); assert.equal(st.reason, 'network_error'); assert.equal(st.needs_auth, false);
  assert.match(st.detail, /Token refresh failed \(network_error\)/);
});

test('OD1: cause SELF_SIGNED_CERT_IN_CHAIN and a 407 are tls_or_proxy_error, needs_auth false', async () => {
  const a = await statusWith(async () => { throw new TypeError('fetch failed', { cause: { code: 'SELF_SIGNED_CERT_IN_CHAIN' } }); });
  assert.equal(a.reason, 'tls_or_proxy_error'); assert.equal(a.needs_auth, false);
  const b = await statusWith(tokenResponse(407, {}));
  assert.equal(b.reason, 'tls_or_proxy_error'); assert.equal(b.needs_auth, false);
});

test('OD1 (A2): 503 and 429 from the token endpoint are network_error, needs_auth false', async () => {
  for (const status of [503, 429, 500]) {
    const st = await statusWith(tokenResponse(status, { error: 'temporarily_unavailable' }));
    assert.equal(st.reason, 'network_error', String(status)); assert.equal(st.needs_auth, false);
  }
});

test('OD1: 400 invalid_grant is expired with the plain message; 400 invalid_client is refresh_failed; both need a sign-in', async () => {
  const a = await statusWith(tokenResponse(400, { error: 'invalid_grant', error_codes: [70008] }));
  assert.equal(a.reason, 'expired'); assert.equal(a.needs_auth, true);
  assert.match(a.detail, /Microsoft rejected your saved agent-index sign-in/);
  const b = await statusWith(tokenResponse(400, { error: 'invalid_client', error_description: 'AADSTS7000215: bad client' }));
  assert.equal(b.reason, 'refresh_failed'); assert.equal(b.needs_auth, true);
  assert.match(b.detail, /AADSTS7000215/);
});

test('OD1: the store write failing after a good refresh is credential_write_failed, needs_auth false', async () => {
  const dir = await credFixture(EXPIRED());
  try {
    await withFetch(tokenResponse(200, { access_token: 'a2', refresh_token: 'r2', expires_in: 3600 }), async () => {
      const a = await adapterOn(dir);
      a._writeCredential = async () => { throw Object.assign(new Error('EACCES: permission denied, open onedrive.json'), { code: 'EACCES' }); };
      const st = await a.getAuthStatus();
      assert.equal(st.reason, 'credential_write_failed'); assert.equal(st.needs_auth, false);
    });
  } finally { await rm(dir, { recursive: true, force: true }); }
});

test('OD1: a read-only onedrive.json in a writable folder is credential_write_failed', { skip: IS_ROOT && 'root ignores file modes' }, async () => {
  const dir = await credFixture(EXPIRED());
  try {
    await chmod(path.join(dir, 'onedrive.json'), 0o444);
    await withFetch(tokenResponse(200, { access_token: 'a2', refresh_token: 'r2', expires_in: 3600 }), async () => {
      const st = await (await adapterOn(dir)).getAuthStatus();
      assert.equal(st.reason, 'credential_write_failed'); assert.equal(st.needs_auth, false);
    });
  } finally { await chmod(path.join(dir, 'onedrive.json'), 0o644).catch(() => {}); await rm(dir, { recursive: true, force: true }); }
});

test('OD1 (lock-file rule): a read-only credential folder makes taking the lock fail: credential_write_failed, never refresh_failed', { skip: NO_FOLDER_MODES }, async () => {
  const dir = await credFixture(EXPIRED());
  let calls = 0;
  try {
    await chmod(dir, 0o555);
    await withFetch(async () => { calls++; return { ok: true, json: async () => ({}) }; }, async () => {
      const st = await (await adapterOn(dir)).getAuthStatus();
      assert.equal(st.reason, 'credential_write_failed'); assert.equal(st.needs_auth, false);
      assert.equal(calls, 0, 'no refresh without the lock');
    });
  } finally { await chmod(dir, 0o755).catch(() => {}); await rm(dir, { recursive: true, force: true }); }
});

test('OD1 (lock-file rule): EACCES, EPERM and EROFS while taking the lock are credential_write_failed', async () => {
  for (const code of ['EACCES', 'EPERM', 'EROFS']) {
    const dir = await credFixture(EXPIRED());
    try {
      const a = await adapterOn(dir);
      a._withCredentialLock = async () => { throw Object.assign(new Error(`${code}: open onedrive.json.lock`), { code }); };
      const st = await a.getAuthStatus();
      assert.equal(st.reason, 'credential_write_failed', code); assert.equal(st.needs_auth, false, code);
      await assert.rejects(() => a._refreshToken(), (e) => e.code === 'NOT_AUTHENTICATED' && e.details.reason === 'credential_write_failed');
    } finally { await rm(dir, { recursive: true, force: true }); }
  }
});

test('OD1: a data call with an expired token and a network failure is NOT_AUTHENTICATED network_error, needs_auth false', async () => {
  const dir = await credFixture(EXPIRED());
  try {
    await withFetch(async () => { throw new TypeError('fetch failed', { cause: { code: 'UND_ERR_CONNECT_TIMEOUT' } }); }, async () => {
      const a = await adapterOn(dir);
      await assert.rejects(() => a.read('/shared/x.md'), (e) => {
        const r = e.toResponse();
        return r.error === 'NOT_AUTHENTICATED' && r.reason === 'network_error' && r.needs_auth === false;
      });
    });
  } finally { await rm(dir, { recursive: true, force: true }); }
});

test('OD1: no credential and expiry without a refresh token both say needs_auth true', async () => {
  const a = makeAdapter(); a.tokens = null;
  assert.deepEqual(await a.getAuthStatus(), { authenticated: false, backend: 'onedrive', reason: 'no_credential', needs_auth: true });
  a.tokens = { access_token: 'x', expires_at: Date.now() - 1000 };
  const st = await a.getAuthStatus();
  assert.equal(st.reason, 'expired'); assert.equal(st.needs_auth, true);
});

// ─── 2.9.0 OD2: a Graph 401 on an unexpired token renews once and retries (part A §4.4) ───

/** Fake Microsoft: token endpoint and Graph. graph(url, authToken) -> { status, body }. */
function fakeMicrosoft({ token, graph }) {
  const seen = { token: 0, graph: [] };
  const fake = async (url, opts = {}) => {
    const u = String(url);
    if (u.includes('/oauth2/v2.0/token')) {
      seen.token++;
      const r = await token(seen.token);
      return { ok: r.status === 200, status: r.status, statusText: '', json: async () => r.body };
    }
    const auth = opts.headers?.Authorization || '';
    seen.graph.push({ url: u, auth });
    const r = await graph(u, auth);
    return {
      ok: r.status >= 200 && r.status < 300, status: r.status, statusText: '',
      headers: new Map(), json: async () => r.body ?? {},
      arrayBuffer: async () => new TextEncoder().encode(r.text ?? '').buffer,
    };
  };
  return { fake, seen };
}

test('OD2: Graph 401 on an unexpired token -> one refresh, one retry, success', async () => {
  const dir = await credFixture({ access_token: 'a1', refresh_token: 'r1', expires_at: Date.now() + 3600_000 });
  const ms = fakeMicrosoft({
    token: () => ({ status: 200, body: { access_token: 'a2', refresh_token: 'r2', expires_in: 3600 } }),
    graph: (u, auth) => (auth === 'Bearer a1' ? { status: 401, body: { error: { code: 'InvalidAuthenticationToken' } } } : { status: 200, body: { size: 5 }, text: 'hello' }),
  });
  try {
    await withFetch(ms.fake, async () => {
      const a = await adapterOn(dir);
      const s = await a.stat('/shared/x.md');
      assert.equal(s.size, 5);
      assert.equal(ms.seen.token, 1, 'one refresh');
      assert.equal(ms.seen.graph.filter((g) => g.auth === 'Bearer a1').length, 1, 'the refused request once');
      assert.equal(a.tokens.access_token, 'a2');
    });
  } finally { await rm(dir, { recursive: true, force: true }); }
});

test('OD2: Graph 401 twice -> the plain expired message', async () => {
  const dir = await credFixture({ access_token: 'a1', refresh_token: 'r1', expires_at: Date.now() + 3600_000 });
  const ms = fakeMicrosoft({
    token: () => ({ status: 200, body: { access_token: 'a2', refresh_token: 'r2', expires_in: 3600 } }),
    graph: () => ({ status: 401, body: { error: { code: 'InvalidAuthenticationToken' } } }),
  });
  try {
    await withFetch(ms.fake, async () => {
      const a = await adapterOn(dir);
      await assert.rejects(() => a.stat('/shared/x.md'), (e) => e.code === 'NOT_AUTHENTICATED'
        && e.details.reason === 'expired' && e.details.needs_auth === true
        && /Microsoft rejected your saved agent-index sign-in/.test(e.message));
      assert.equal(ms.seen.token, 1, 'renewed once only');
    });
  } finally { await rm(dir, { recursive: true, force: true }); }
});

test('OD2: Graph 401 and the renewal rejected (invalid_grant) -> the plain expired message', async () => {
  const dir = await credFixture({ access_token: 'a1', refresh_token: 'r1', expires_at: Date.now() + 3600_000 });
  const ms = fakeMicrosoft({
    token: () => ({ status: 400, body: { error: 'invalid_grant', error_codes: [50173] } }),
    graph: () => ({ status: 401, body: {} }),
  });
  try {
    await withFetch(ms.fake, async () => {
      const a = await adapterOn(dir);
      await assert.rejects(() => a.read('/shared/x.md'), (e) => e.code === 'NOT_AUTHENTICATED'
        && e.details.reason === 'expired' && /Never copy your sign-in/.test(e.message) && /AADSTS50173/.test(e.details.refresh_detail));
    });
  } finally { await rm(dir, { recursive: true, force: true }); }
});

test('OD2: a Graph 401 with the renewal unreachable is the transient network_error, not expired', async () => {
  const dir = await credFixture({ access_token: 'a1', refresh_token: 'r1', expires_at: Date.now() + 3600_000 });
  const ms = fakeMicrosoft({
    token: () => { throw new TypeError('fetch failed', { cause: { code: 'ECONNRESET' } }); },
    graph: () => ({ status: 401, body: {} }),
  });
  try {
    await withFetch(ms.fake, async () => {
      const a = await adapterOn(dir);
      await assert.rejects(() => a.list('/shared'), (e) => e.code === 'NOT_AUTHENTICATED'
        && e.details.reason === 'network_error' && e.details.needs_auth === false);
    });
  } finally { await rm(dir, { recursive: true, force: true }); }
});

test('OD2: noAuthRetry skips the renewal (exchangeCode runs under the library\'s lock)', async () => {
  const dir = await credFixture({ access_token: 'a1', refresh_token: 'r1', expires_at: Date.now() + 3600_000 });
  const ms = fakeMicrosoft({ token: () => ({ status: 500, body: {} }), graph: () => ({ status: 401, body: {} }) });
  try {
    await withFetch(ms.fake, async () => {
      const a = await adapterOn(dir);
      await assert.rejects(() => a._graph('/me', { noAuthRetry: true }), (e) => e.status === 401);
      assert.equal(ms.seen.token, 0);
    });
  } finally { await rm(dir, { recursive: true, force: true }); }
});
