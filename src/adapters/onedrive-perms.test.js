// 2.9.0 (core 4.3.0 part E §4.5, §6): aifs_get_permissions listing version 2 on OneDrive.
// One shape on both backends (library permissions.js): visible true with every entry, or
// visible false (not_editor | backend_refused | incomplete_listing) with permissions []
// and what Graph did show under partial_permissions. Visibility is decided on the
// unfiltered entries; include_inherited:false filters afterwards.
import { test } from 'node:test';
import assert from 'node:assert/strict';
import { OneDriveAdapter } from './onedrive.js';

const CONN = { tenant_id: 't', client_id: 'c', site_id: 'S', drive_id: 'D' };

function graphError(status, code, message = `Graph ${status}`) {
  const e = new Error(message); e.status = status; e.body = { error: { code, message } }; return e;
}

/** An adapter whose item resolves to ITEM; perms is the Graph value[] (or an error to throw). */
function permAdapter(perms, { itemMeta = { id: 'ITEM', parentReference: { driveId: 'D', id: 'PARENT' } } } = {}) {
  const a = new OneDriveAdapter();
  a.connection = CONN;
  a.tokens = { access_token: 't', expires_at: Date.now() + 3600_000 };
  a._resolveItemId = async () => 'ITEM';
  a._graph = async (url) => {
    if (url.endsWith('/items/ITEM/permissions')) {
      if (perms instanceof Error) throw perms;
      return { status: 200, json: async () => ({ value: perms }) };
    }
    if (url.includes('/items/ITEM?$select=')) {
      if (itemMeta instanceof Error) throw itemMeta;
      return { status: 200, json: async () => itemMeta };
    }
    throw graphError(404, 'itemNotFound');
  };
  return a;
}

const OWNER = { id: 'p-owner', roles: ['owner'], grantedToV2: { user: { email: 'owner@example.com' } } };
const EDITOR_GROUP = { id: 'p-group', roles: ['write'], grantedToV2: { group: { email: 'team@example.com', displayName: 'Team' } } };
const SITE_MEMBERS = { id: 'p-site', roles: ['write'], grantedToV2: { siteGroup: { loginName: 'Members', displayName: 'Members' } } };
const READER = { id: 'p-read', roles: ['read'], grantedToV2: { user: { email: 'reader@example.com' } } };
const ORG_EDIT_LINK = { id: 'p-link', roles: ['write'], link: { scope: 'organization', type: 'edit' } };
const ANON_LINK = { id: 'p-anon', roles: ['read'], link: { scope: 'anonymous', type: 'view' } };
const FULL = { id: 'p-full', roles: ['sp.full control'], grantedToV2: { siteUser: { loginName: 'i:0#.f|membership|admin@example.com', email: 'admin@example.com' } } };
const INHERITED = { id: 'p-inh', roles: ['write'], grantedToV2: { user: { email: 'folder@example.com' } }, inheritedFrom: { id: 'PARENT', driveId: 'D', path: '/drives/D/root:/shared' } };

test('an owner\'s listing: visible, listing_version 2, parent and drive, subject_type and raw backend_role per entry', async () => {
  const r = await permAdapter([OWNER, EDITOR_GROUP, SITE_MEMBERS, READER, ORG_EDIT_LINK, ANON_LINK, FULL]).getPermissions('/shared/x');
  assert.equal(r.listing_version, 2); assert.equal(r.visible, true);
  assert.equal(r.path, '/shared/x'); assert.equal(r.item_id, 'ITEM'); assert.equal(r.drive_id, 'D');
  assert.deepEqual(r.parent, { id: 'PARENT', drive_id: 'D' });
  assert.equal(r.caller_can_edit, null, 'OneDrive has no per-caller capabilities');
  const by = Object.fromEntries(r.permissions.map((p) => [p.permission_id, p]));
  assert.equal(by['p-owner'].subject_type, 'user'); assert.equal(by['p-owner'].role, 'writer');
  assert.equal(by['p-owner'].backend_role, 'owner'); assert.equal(by['p-owner'].backend_role_name, 'Owner');
  assert.equal(by['p-group'].subject_type, 'group'); assert.equal(by['p-group'].backend_role_name, 'Can edit');
  assert.equal(by['p-site'].subject_type, 'site_group');
  assert.equal(by['p-read'].backend_role, 'read'); assert.equal(by['p-read'].backend_role_name, 'Can view'); assert.equal(by['p-read'].role, 'reader');
  assert.equal(by['p-link'].subject_type, 'link'); assert.equal(by['p-link'].subject, 'link:organization');
  assert.equal(by['p-anon'].subject_type, 'anyone');
  assert.equal(by['p-full'].subject_type, 'user'); assert.equal(by['p-full'].backend_role, 'sp.full control'); assert.equal(by['p-full'].backend_role_name, 'Full control');
  for (const p of r.permissions) {
    assert.equal(p.inherited, null, 'no inheritedFrom: unknown, never false');
    assert.equal(p.inherited_from, null); assert.equal(p.inherited_from_id, null); assert.equal(p.inherited_from_drive_id, null);
    assert.equal(p.inherited_via, null); assert.equal(p.granted_date, null);
  }
});

test('inheritedFrom present -> inherited true with inherited_from, inherited_from_id, inherited_from_drive_id, inherited_via folder', async () => {
  const r = await permAdapter([OWNER, INHERITED]).getPermissions('/shared/x');
  const e = r.permissions.find((p) => p.permission_id === 'p-inh');
  assert.equal(e.inherited, true); assert.equal(e.inherited_from, '/shared');
  assert.equal(e.inherited_from_id, 'PARENT'); assert.equal(e.inherited_from_drive_id, 'D'); assert.equal(e.inherited_via, 'folder');
});

test('a 403 on the listing -> visible false, backend_refused (a result, not ACCESS_DENIED)', async () => {
  const r = await permAdapter(graphError(403, 'accessDenied', 'Access denied')).getPermissions('/shared/x');
  assert.equal(r.visible, false); assert.equal(r.reason, 'backend_refused');
  assert.deepEqual(r.permissions, []); assert.deepEqual(r.partial_permissions, []);
  assert.match(r.message, /I can't see who has access to \/shared\/x/);
  assert.deepEqual(r.parent, { id: 'PARENT', drive_id: 'D' });
});

test('a throttling or quota 403 on the listing is BACKEND_ERROR with its reason, never visible false', async () => {
  await assert.rejects(() => permAdapter(graphError(403, 'quotaLimitReached', 'quota')).getPermissions('/shared/x'),
    (e) => e.code === 'BACKEND_ERROR' && e.details.reason === 'quotaLimitReached');
  await assert.rejects(() => permAdapter(graphError(403, 'activityRateLimitExceeded', 'slow down')).getPermissions('/shared/x'),
    (e) => e.code === 'BACKEND_ERROR' && e.details.reason === 'activityRateLimitExceeded');
});

test('an empty 200 -> not_editor; only read entries -> incomplete_listing with partial_permissions', async () => {
  const empty = await permAdapter([]).getPermissions('/shared/x');
  assert.equal(empty.visible, false); assert.equal(empty.reason, 'not_editor');
  const reads = await permAdapter([READER, ANON_LINK]).getPermissions('/shared/x');
  assert.equal(reads.visible, false); assert.equal(reads.reason, 'incomplete_listing');
  assert.deepEqual(reads.permissions, []);
  assert.deepEqual(reads.partial_permissions.map((p) => p.permission_id), ['p-read', 'p-anon']);
});

test('a listing whose only write entry is an organization edit link -> incomplete_listing (links never count as editors)', async () => {
  const r = await permAdapter([READER, ORG_EDIT_LINK]).getPermissions('/shared/x');
  assert.equal(r.visible, false); assert.equal(r.reason, 'incomplete_listing');
});

test('include_inherited false with every editor inherited -> still visible, inherited entries removed; null entries kept', async () => {
  const r = await permAdapter([INHERITED, READER]).getPermissions('/shared/x', { includeInherited: false });
  assert.equal(r.visible, true, 'visibility decided on the unfiltered entries');
  assert.deepEqual(r.permissions.map((p) => p.permission_id), ['p-read']);
  const all = await permAdapter([INHERITED, READER]).getPermissions('/shared/x');
  assert.deepEqual(all.permissions.map((p) => p.permission_id), ['p-inh', 'p-read']);
});

test('hidden listing with include_inherited false -> partial_permissions is the unfiltered entries (same as gdrive)', async () => {
  const INH_READ = { ...INHERITED, id: 'p-inh-read', roles: ['read'] };
  const r = await permAdapter([INH_READ, READER]).getPermissions('/shared/x', { includeInherited: false });
  assert.equal(r.visible, false); assert.equal(r.reason, 'incomplete_listing');
  assert.deepEqual(r.permissions, []);
  assert.deepEqual(r.partial_permissions.map((p) => p.permission_id), ['p-inh-read', 'p-read']);
});

test('OP-9: parentReference copied; a drive root (or an unreadable item) has parent null', async () => {
  const root = await permAdapter([OWNER], { itemMeta: { id: 'ITEM', root: {}, parentReference: { driveId: 'D' } } }).getPermissions('/');
  assert.equal(root.parent, null); assert.equal(root.drive_id, 'D');
  const unreadable = await permAdapter([OWNER], { itemMeta: graphError(500, 'generalException') }).getPermissions('/shared/x');
  assert.equal(unreadable.parent, null); assert.equal(unreadable.drive_id, null); assert.equal(unreadable.visible, true);
});

test('a 404 on the listing stays PATH_NOT_FOUND; a 401 is the plain expired message', async () => {
  await assert.rejects(() => permAdapter(graphError(404, 'itemNotFound')).getPermissions('/shared/x'), (e) => e.code === 'PATH_NOT_FOUND');
  await assert.rejects(() => permAdapter(graphError(401, 'InvalidAuthenticationToken')).getPermissions('/shared/x'),
    (e) => e.code === 'NOT_AUTHENTICATED' && /Microsoft rejected your saved agent-index sign-in/.test(e.message));
});
