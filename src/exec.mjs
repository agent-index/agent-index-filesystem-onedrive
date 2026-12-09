#!/usr/bin/env node

/**
 * aifs-exec — On-demand single-invocation executor for the AIFS filesystem
 * (Microsoft OneDrive / SharePoint adapter).
 *
 * Executes exactly one tool call per invocation and exits. Called via bash:
 *   node aifs-exec.bundle.js aifs_read '{"path":"/projects/foo/project.md"}'
 *
 * Mirrors the gdrive executor: default-quiet output, byte-exact read stdout,
 * persisted path cache, content/content_file/content_stdin write payloads,
 * and if_revision pass-through for revision-aware writes.
 *
 * 2.9.0 (core 4.3.0): sign-in through the shared library (startSignIn /
 * completeSignIn; outside Cowork a detached listener started as
 * `exec.mjs --aifs-auth-listener` picks up the browser's reply), aifs_auth_status
 * through authStatusResponse, arguments a tool doesn't take refused before any
 * configuration or network call, the library path cache (saved only when it
 * changed), and an AIFS_VERBOSE trace of path resolution and Graph calls.
 */

import { fileURLToPath } from 'node:url';
import {
  initEnvironment,
  loadConfig,
  // CI-025 (shared library 2.3.0): org path resolution and session state.
  resolveOrgMap,
  canonicalizeArgs,
  touchesMappedPrefix,
  isProtectedOrgPath,
  missingSegments,
  needsOrgMap,
  hasBareIdAnchor,
  pathArgs,
  matchOrgPrefix,
  IDEMPOTENT_TOOLS,
  // 2.4.0: sign-in, argument check, path cache, trace, responses.
  authStatusResponse,
  startSignIn,
  completeSignIn,
  runAuthListener,
  LISTENER_FLAG,
  checkArgs,
  loadPathCache,
  savePathCache,
  createTrace,
  stripDebugFields,
  responseForUnknownError,
} from '@agent-index/filesystem';
import { AifsError } from '@agent-index/filesystem/errors';
import { TOOL_ARGS, WRITE_BATCH_ENTRY_ARGS, WARN_ONLY_ARGS, NEXT_RELEASE } from './tool-args.mjs';
import { OneDriveAdapter } from './adapters/onedrive.js';
import { readFile } from 'node:fs/promises';

const VERBOSE = process.env.AIFS_VERBOSE === '1' || process.argv.includes('--verbose');

function normalizePathArgs(args) {
  if (!args || typeof args !== 'object') return args;
  if (Array.isArray(args)) return args; // never reshape a non-object (the argument check refuses it)
  const out = { ...args };
  // NOTE: do not touch id:{itemId} anchors (no backslashes) — only logical paths.
  const fix = (p) => (typeof p === 'string' && !p.startsWith('id:') ? p.replace(/\\/g, '/') : p);
  for (const key of ['path', 'source', 'destination', 'scope']) {
    if (typeof out[key] === 'string') out[key] = fix(out[key]);
  }
  if (Array.isArray(out.entries)) out.entries = out.entries.map((e) => (e && typeof e.path === 'string' ? { ...e, path: fix(e.path) } : e));
  if (Array.isArray(out.paths)) out.paths = out.paths.map(fix);
  return out;
}

// ─── Path cache scope ─────────────────────────────────────────────────

/** The saved path cache belongs to one site library (part E §2.3, E9). */
function pathCacheScope(connection) {
  const site = connection?.site_id || '';
  const drive = connection?.drive_id || '';
  return site || drive ? `${site}|${drive}` : null;
}

// ─── Tool routing ─────────────────────────────────────────────────────

function requireArgs(toolName, args, required) {
  const missing = [];
  for (const entry of required) {
    const [key, kind] = Array.isArray(entry) ? entry : [entry, null];
    const v = args[key];
    if (v === undefined || v === null) { missing.push(key); continue; }
    if (kind === 'path' && (typeof v !== 'string' || v === '')) missing.push(key);
  }
  if (missing.length > 0) {
    throw new AifsError('INVALID_ARGS',
      `${toolName}: missing or empty required argument(s): ${missing.join(', ')}`,
      { tool: toolName, missing });
  }
}

async function routeToolCall(adapter, toolName, args, ctx = {}) {
  switch (toolName) {
    case 'aifs_read':
      requireArgs(toolName, args, [['path', 'path']]);
      // 2.9.0 (C2 #19): encoding "base64" always returns the base64: form.
      return adapter.read(args.path, { encoding: args.encoding });

    case 'aifs_write': {
      requireArgs(toolName, args, [['path', 'path']]);
      let content = args.content;
      if (content === undefined || content === null) {
        if (typeof args.content_file === 'string' && args.content_file.length > 0) {
          const payload = await readFile(args.content_file);
          content = args.encoding === 'base64' ? payload.toString('base64') : payload.toString('utf-8');
        } else if (args.content_stdin === true) {
          const chunks = [];
          for await (const chunk of process.stdin) chunks.push(chunk);
          const payload = Buffer.concat(chunks);
          content = args.encoding === 'base64' ? payload.toString('base64') : payload.toString('utf-8');
        } else {
          requireArgs(toolName, args, ['content']);
        }
      }
      if (args.encoding === 'base64' && !content.startsWith('base64:')) {
        content = 'base64:' + content;
      }
      const writeOptions = {};
      if (typeof args.if_revision === 'string' && args.if_revision.length > 0) {
        writeOptions.ifRevision = args.if_revision;
      }
      const res = await adapter.write(args.path, content, writeOptions);
      return {
        success: true,
        path: args.path,
        revision: res?.revision ?? null,
        ...(res?.guard_check ? { guard_check: res.guard_check } : {}),
        ...(res?.superseded_by ? { superseded_by: res.superseded_by } : {}),
        ...(res?.duplicates ? { duplicates: res.duplicates } : {}),
      };
    }

    case 'aifs_list': {
      requireArgs(toolName, args, [['path', 'path']]);
      const entries = await adapter.list(args.path, args.recursive ?? false);
      return { entries };
    }

    case 'aifs_exists':
      requireArgs(toolName, args, [['path', 'path']]);
      return adapter.exists(args.path);

    case 'aifs_stat':
      requireArgs(toolName, args, [['path', 'path']]);
      return adapter.stat(args.path);

    case 'aifs_delete': {
      requireArgs(toolName, args, [['path', 'path']]);
      await adapter.delete(args.path);
      return { success: true };
    }

    case 'aifs_copy': {
      requireArgs(toolName, args, [['source', 'path'], ['destination', 'path']]);
      await adapter.copy(args.source, args.destination);
      return { success: true };
    }

    case 'aifs_auth_status':
      // 2.9.0 (part A §2.2): the library composes the answer (bootstrap, auth_reason,
      // saved_identity), from local files only, the same way on both adapters.
      return authStatusResponse({
        status: await adapter.getAuthStatus(),
        credentialStore: ctx.credentialStore,
        configPath: process.env.AIFS_CONFIG_PATH,
      });

    case 'aifs_authenticate': {
      // pkcerestart (bug 20260615-8d20ea22-pkcerestart): if the caller passes an
      // auth_code but forgets action:"complete", infer complete.
      const action = args.action || (args.auth_code ? 'complete' : 'start');
      if (action === 'start') {
        // 2.9.0 (part A §2.6.3): the shared library reuses a sign-in in progress (under 10
        // minutes old) unless force:true; outside Cowork it also starts a listener on this
        // computer (this file, run with --aifs-auth-listener) so nothing needs pasting.
        return startSignIn({
          adapter,
          credentialStore: ctx.credentialStore,
          force: !!args.force,
          listenerEntry: fileURLToPath(import.meta.url),
        });
      }
      if (action === 'complete') {
        // auth_code must be the whole redirected address (code and state); a bare code is refused.
        return completeSignIn({ adapter, credentialStore: ctx.credentialStore, auth_code: args.auth_code });
      }
      throw new AifsError('INVALID_ARGS', `Unknown auth action: ${action}`,
        { tool: toolName, valid_actions: ['start', 'complete'] });
    }

    // ─── adapter-internal helper (onedrive only) — used by create-org ──
    case 'aifs_resolve_site': {
      requireArgs(toolName, args, ['site_url']);
      return adapter.resolveSite(args.site_url);
    }

    // Resolve a member reference (email/UPN/objectId) to the tenant's grantable
    // identity {id, upn, mail}. Used by invite-member to persist sharing_identity
    // (identitymap). gdrive has no such tool (it returns UNKNOWN_TOOL): there the
    // member's email is the grantable identity, so callers use it as is.
    case 'aifs_resolve_identity': {
      // Accept the common aliases callers reach for (email/subject/identity/upn/…)
      // rather than requiring exactly `ref` — requiring the one exact key cost a
      // wasted round-trip in a real invite (resolve-ref-arg hiccup). Coalesce, then
      // still requireArgs so a truly empty call gets the clear missing-arg error.
      const ref = args.ref ?? args.email ?? args.subject ?? args.identity
        ?? args.upn ?? args.user ?? args.member ?? args.recipient;
      requireArgs(toolName, { ref }, ['ref']);
      return adapter.resolveIdentity(ref);
    }

    // ─── v2.0 access-control ops ──
    case 'aifs_share': {
      requireArgs(toolName, args, [['path', 'path'], 'subject', 'role']);
      return adapter.share(args.path, args.subject, args.role, {});
    }
    case 'aifs_unshare': {
      requireArgs(toolName, args, [['path', 'path'], 'subject']);
      return adapter.unshare(args.path, args.subject);
    }
    case 'aifs_get_permissions': {
      requireArgs(toolName, args, [['path', 'path']]);
      // include_inherited (SPEC, default true): false = only grants made on this exact item.
      const options = {};
      if (Object.prototype.hasOwnProperty.call(args, 'include_inherited')) {
        options.includeInherited = args.include_inherited;
      }
      return adapter.getPermissions(args.path, options);
    }
    case 'aifs_search': {
      requireArgs(toolName, args, ['scope']);
      return adapter.search({ scope: args.scope, type: args.type, nameContains: args.name_contains, maxResults: args.max_results });
    }
    case 'aifs_transfer_ownership': {
      requireArgs(toolName, args, [['path', 'path'], 'new_owner']);
      return adapter.transferOwnership(args.path, args.new_owner);
    }

    // ─── Batch ops (bulkuploadserial) — many files in ONE process ──────
    case 'aifs_write_batch': {
      requireArgs(toolName, args, ['entries']);
      if (!Array.isArray(args.entries) || args.entries.length === 0) {
        throw new AifsError('INVALID_ARGS', `${toolName}: 'entries' must be a non-empty array of {path, content|content_file}`, { tool: toolName });
      }
      const resolved = [];
      for (let i = 0; i < args.entries.length; i++) {
        const e = args.entries[i];
        if (!e || typeof e.path !== 'string' || e.path === '') {
          throw new AifsError('INVALID_ARGS', `${toolName}: entries[${i}] is missing a 'path'`, { tool: toolName, index: i });
        }
        let content = e.content;
        if (content === undefined || content === null) {
          if (typeof e.content_file === 'string' && e.content_file.length > 0) {
            const payload = await readFile(e.content_file);
            content = e.encoding === 'base64' ? payload.toString('base64') : payload.toString('utf-8');
          } else {
            throw new AifsError('INVALID_ARGS', `${toolName}: entries[${i}] ('${e.path}') has neither 'content' nor 'content_file'`, { tool: toolName, index: i });
          }
        }
        if (e.encoding === 'base64' && !content.startsWith('base64:')) content = 'base64:' + content;
        resolved.push({ path: e.path.replace(/\\/g, '/'), content });
      }
      return adapter.writeBatch(resolved);
    }

    case 'aifs_stat_batch': {
      requireArgs(toolName, args, ['paths']);
      if (!Array.isArray(args.paths) || args.paths.length === 0) {
        throw new AifsError('INVALID_ARGS', `${toolName}: 'paths' must be a non-empty array`, { tool: toolName });
      }
      const paths = args.paths.map(p => (typeof p === 'string' ? p.replace(/\\/g, '/') : p));
      return adapter.statBatch(paths);
    }

    default:
      throw new AifsError('UNKNOWN_TOOL', `Unknown tool: ${toolName}`, { tool: toolName });
  }
}

// ─── Sign-in listener mode (part A §2.6.6) ────────────────────────────

/**
 * `exec.mjs --aifs-auth-listener`: started detached by aifs_authenticate start outside
 * Cowork. Serves the pending sign-in in the credential folder until it is completed,
 * replaced or 10 minutes old, then exits. Never reaches the argument check or the org map.
 */
async function listenerMain() {
  initEnvironment();
  let config;
  try { config = await loadConfig(); } catch { process.exit(1); }
  if (config.backend !== 'onedrive') process.exit(1);
  const adapter = new OneDriveAdapter();
  try { await adapter.initialize(config.connection, config.auth.credentialStore); } catch { process.exit(1); }
  await runAuthListener({ adapter, credentialStore: config.auth.credentialStore });
  process.exit(0);
}

// ─── Main ─────────────────────────────────────────────────────────────

async function main() {
  if (process.argv[2] === LISTENER_FLAG) {
    await listenerMain();
    return;
  }
  const args = process.argv.slice(2);
  if (args.length === 0 || args[0] === '--help' || args[0] === '-h') {
    console.log(JSON.stringify({
      usage: 'aifs-exec <tool_name> [json_args]',
      tools: ['aifs_read', 'aifs_write', 'aifs_list', 'aifs_exists', 'aifs_stat',
        'aifs_delete', 'aifs_copy', 'aifs_auth_status', 'aifs_authenticate', 'aifs_resolve_site',
        'aifs_resolve_identity', 'aifs_share', 'aifs_unshare', 'aifs_get_permissions',
        'aifs_search', 'aifs_transfer_ownership',
        'aifs_write_batch', 'aifs_stat_batch'],
      // Argument signatures, kept in step with routeToolCall above.
      // "?" = optional. An argument the tool doesn't take is refused with INVALID_ARGS,
      // naming it and the arguments the tool takes.
      arguments: {
        aifs_read: '{path, encoding?: "base64"}',
        aifs_write: '{path, content | content_file | content_stdin, encoding?, if_revision?}',
        aifs_list: '{path, recursive?}',
        aifs_exists: '{path}',
        aifs_stat: '{path}',
        aifs_delete: '{path}',
        aifs_copy: '{source, destination}',
        aifs_auth_status: '{}',
        aifs_authenticate: '{action?: "start"|"complete", auth_code?, force?}',
        aifs_resolve_site: '{site_url}',
        aifs_resolve_identity: '{ref} (aliases: email, subject, identity, upn, user, member, recipient)',
        aifs_share: '{path, subject, role} (inherit is accepted and ignored on OneDrive)',
        aifs_unshare: '{path, subject}',
        aifs_get_permissions: '{path, include_inherited?}',
        aifs_search: '{scope, name_contains?, type?: "file"|"folder"|"any", max_results?}',
        aifs_transfer_ownership: '{path, new_owner} (not implemented on OneDrive)',
        aifs_write_batch: '{entries: [{path, content | content_file, encoding?}]}',
        aifs_stat_batch: '{paths: [...]}',
      },
      notes: [
        'An argument a tool doesn\'t take is refused (INVALID_ARGS), naming it and the arguments the tool takes (with a suggestion when one fits). Fix the name and retry.',
        'aifs_write: give exactly one of content, content_file, content_stdin. Inline content is bounded by the OS argument limit (~128 KiB); content_file and content_stdin have no size limit. If more than one is given, content wins, then content_file, then content_stdin (a warning on stderr names the ignored ones).',
        'encoding "base64" on aifs_write: a content_file / content_stdin payload is the raw bytes themselves; the executor encodes them. Don\'t put base64 text in the file (it would be stored as that text). An inline content string must itself be base64.',
        'aifs_read encoding "base64": always returns base64: followed by the base64 of the bytes, printed as is (not JSON); without it, text files come back as text and binary files in the base64: form.',
        'if_revision: revision (cTag) from aifs_stat; the write fails with REVISION_CONFLICT if the file has changed since, or has been deleted (reason file_missing). On OneDrive the guarded write is one conditional request (If-Match); for files over 4 MB the tag is checked again just before the upload completes (reason changed_during_upload) and the version history is checked after it: a version that landed in between is put back and the write reports REVISION_CONFLICT (stage after_write, restored true/false/"uncertain"). Retries after a failed size or end-marker check carry the tag of this call\'s own upload and never overwrite another save. superseded_by on a successful write: your save landed and someone saved after you. guard_check "unconfirmed": the after-check couldn\'t read the version history.',
        'aifs_get_permissions returns listing_version 2: visible false means you can\'t see the item\'s sharing (not that nobody has access); entries carry subject_type, backend_role, inherited (true or null), inherited_from_id, inherited_from_drive_id.',
        'Paths: absolute paths address the org SharePoint library; id:{item_id} is your own OneDrive (retried once on the site library if not found); id:{drive_id}:{item_id} is that drive. aifs_search scope takes a path or an id: anchor.',
        'Org locations are addressed by plain path: /org-config.json, /members-registry.json, /shared/..., /{collection}/... The executor finds them from org-config on the org site drive (2.8.0). Drive-qualified id:{drive_id}:{item_id} addresses still work and pass through unchanged.',
        'aifs_authenticate {action?: "start"|"complete", auth_code?, force?}: start: in Cowork, returns a link and expects the whole redirected address back; elsewhere, also starts a sign-in listener on this computer (status awaiting_callback) so nothing needs pasting. A second start within 10 minutes returns the same link; force:true starts over. complete: auth_code must be the whole address from the browser\'s address bar (it carries code and state); a bare code is refused. With no auth_code it waits up to 20 s for the listener.',
        'aifs_auth_status also returns bootstrap: ready | needs_auth | needs_setup, from local files only, plus auth_reason (a busy or unreachable sign-in: credential_lock_busy, network_error, tls_or_proxy_error, credential_write_failed; not a reason to sign in again) and saved_identity (the saved email when not signed in). needs_setup means no member workspace on this install; when the signed-in account (e.g. a Microsoft UPN) is not the agent-index email, identity_match is false and member_hash is the only local workspace (null if there are several: resolve from the member\'s agent-index email).',
        'AIFS_VERBOSE=1 prints each path-resolution step (cache hit or miss, org-map prefix, anchor drive, Graph calls) with timings on stderr.',
      ],
    }, null, 2));
    process.exit(0);
  }

  const toolName = args[0];
  let toolArgs = {};
  if (args[1] && !args[1].startsWith('--')) {
    try { toolArgs = JSON.parse(args[1]); }
    catch (err) {
      console.log(JSON.stringify({ error: 'INVALID_ARGS', message: `Failed to parse JSON arguments: ${err.message}`, input_preview: args[1].slice(0, 120) }));
      process.exit(1);
    }
  }

  // 2.9.0 (part E §5, O25): an argument the tool doesn't take is refused, before
  // normalizePathArgs (which would reshape an array), configuration, sign-in or any
  // network call. Warn-only arguments and content-source duplicates go to stderr
  // (stdout stays the tool's output, byte-exact for aifs_read).
  const chk = checkArgs(toolName, toolArgs, {
    toolArgs: TOOL_ARGS, batchEntryArgs: WRITE_BATCH_ENTRY_ARGS, warnOnly: WARN_ONLY_ARGS, nextRelease: NEXT_RELEASE,
  });
  for (const w of chk.warnings || []) {
    try { process.stderr.write(`aifs-exec: warning: ${w}\n`); } catch { /* warnings are best-effort */ }
  }
  // The library's check never breaks a call: on an internal fault it returns no error and says
  // why it was skipped, and the call runs as before.
  if (chk.skipped) {
    try { process.stderr.write(`aifs-exec: warning: argument check skipped (${chk.skipped})\n`); } catch { /* best effort */ }
  }
  if (chk.error) {
    console.log(JSON.stringify({ error: chk.error.code, message: chk.error.message, ...chk.error.details }, null, 2));
    process.exit(1);
  }
  toolArgs = normalizePathArgs(toolArgs);

  initEnvironment();

  let config;
  try { config = await loadConfig(); }
  catch (err) { console.log(JSON.stringify({ error: 'CONFIG_ERROR', message: err.message })); process.exit(1); }

  if (config.backend !== 'onedrive') {
    console.log(JSON.stringify({ error: 'CONFIG_ERROR', message: `This package only supports "onedrive" backend. Config specifies "${config.backend}".` }));
    process.exit(1);
  }

  const adapter = new OneDriveAdapter();
  try { await adapter.initialize(config.connection, config.auth.credentialStore); }
  catch (err) { console.log(JSON.stringify({ error: 'INIT_ERROR', message: `Adapter initialization failed: ${err.message}` })); process.exit(1); }

  const trace = createTrace({ enabled: VERBOSE });
  adapter.setTrace(trace);

  const credentialStore = config.auth.credentialStore;
  // 2.9.0 (part E §2.3): the library's path cache, scoped to the site library, saved only
  // when it changed and expiring 30 minutes after its first save.
  const cacheScope = pathCacheScope(config.connection);
  adapter.pathCache = await loadPathCache(credentialStore, { scope: cacheScope });

  // CI-025 (technical design §2-§3): org map. On OneDrive plain paths already
  // work; seeding registers the org's own item ids on the site drive so a bare
  // id: for an org item skips the own-drive probe. resolveOrgMap never throws.
  const warn = (m) => { try { process.stderr.write(m + '\n'); } catch { /* ignore */ } };
  let orgMap = null;
  let orgMapReason = null;
  // A bare id: also loads the (normally saved) map, so org ids are seeded before the
  // call and skip the own-drive probe (B14, technical design §2.6).
  if (needsOrgMap(toolName, toolArgs) || hasBareIdAnchor(toolName, toolArgs)) {
    try {
      const ctx = { config, adapter, credentialStore, warn };
      let r = await resolveOrgMap(ctx);
      orgMap = r.map;
      if (VERBOSE && orgMap) warn(`aifs: org map: ${r.rebuilt ? 'built from org-config' + (r.persist === false ? ' (not saved: a check failed transiently)' : ' and saved') : 'from the saved file'} (${Object.keys(orgMap.prefixes || {}).length} prefixes)`);
      if (!orgMap) {
        orgMapReason = r.reason;
        warn(`aifs: org map unavailable (${r.reason}); paths resolved without it`);
      } else {
        for (const seg of missingSegments(orgMap, toolName, toolArgs)) {
          r = await resolveOrgMap({ ...ctx, mode: 'missing-prefix', segment: seg });
          if (r.map) orgMap = r.map;
          if (VERBOSE && r.rebuilt && orgMap) warn(`aifs: org map: rebuilt for /${seg} (org-config changed)${r.persist === false ? ', not saved' : ' and saved'} (${Object.keys(orgMap.prefixes || {}).length} prefixes)`);
        }
        if (VERBOSE) {
          for (const p of pathArgs(toolName, toolArgs)) {
            const m = matchOrgPrefix(orgMap, p);
            trace(m ? `org map: ${p} -> prefix ${m.prefix} (id ${m.entry?.id ?? 'unknown'})` : `org map: ${p} -> no org prefix`);
          }
        }
        toolArgs = canonicalizeArgs(orgMap, toolName, toolArgs);
        adapter.seedOrgPrefixes(orgMap.prefixes);
      }
    } catch (err) {
      // Never let org path resolution fail a call (technical design §2.5).
      orgMap = null;
      orgMapReason = `org_map_error:${err?.message || 'error'}`;
      warn(`aifs: org map unavailable (${orgMapReason}); paths resolved without it`);
    }
  }

  let exitCode = 0;
  try {
    if (toolName === 'aifs_delete' && orgMap && isProtectedOrgPath(orgMap, toolArgs?.path)) {
      throw new AifsError('PROTECTED_ORG_PATH',
        `aifs_delete refused: "${toolArgs.path}" is an org root (the shared root, a collection folder, org-config or the members registry).`,
        { path: toolArgs.path });
    }
    let result;
    try {
      result = await routeToolCall(adapter, toolName, toolArgs, { credentialStore });
    } catch (err) {
      const notFound = err?.code === 'FILE_NOT_FOUND' || err?.code === 'PATH_NOT_FOUND';
      if (!(orgMap && notFound && IDEMPOTENT_TOOLS.has(toolName) && touchesMappedPrefix(orgMap, toolName, toolArgs))) throw err;
      const r = await resolveOrgMap({ config, adapter, credentialStore, mode: 'not-found', warn });
      if (!r.rebuilt || !r.map) throw err;
      orgMap = r.map;
      adapter.seedOrgPrefixes(orgMap.prefixes);
      result = await routeToolCall(adapter, toolName, toolArgs, { credentialStore });
    }
    const stripped = typeof result === 'string' ? result : stripDebugFields(result, { verbose: VERBOSE });
    if (typeof stripped === 'string') {
      // Byte-exact: file content is emitted without an appended newline
      // (parity with gdrive 2.6.0 F4 — console.log would poison hashes/diffs).
      process.stdout.write(stripped);
    } else {
      console.log(JSON.stringify(stripped, null, 2));
    }
  } catch (err) {
    exitCode = 1;
    if (err instanceof AifsError) {
      const resp = stripDebugFields(err.toResponse(), { verbose: VERBOSE });
      // §2.5: a call that ran without the org map and still failed says why the map was missing.
      if (orgMapReason && resp && typeof resp === 'object') resp.org_map = orgMapReason;
      console.log(JSON.stringify(resp, null, 2));
    } else {
      // 2.9.0 (C2 #18): a raw backend error gets the standard response (a permission 403 is
      // ACCESS_DENIED, a throttling or quota 403 BACKEND_ERROR with its reason, a 401 NOT_AUTHENTICATED).
      const attempted = toolArgs?.path ?? toolArgs?.source ?? toolArgs?.scope;
      console.log(JSON.stringify(responseForUnknownError(err, typeof attempted === 'string' ? attempted : undefined)));
    }
  } finally {
    // CI-025: save the path cache after errors too; 2.9.0: only when it changed.
    await savePathCache(credentialStore, adapter.pathCache, { scope: cacheScope });
    if (VERBOSE) trace.summary(toolName);
  }
  if (exitCode) process.exit(exitCode);
}

main();
