// tool-args.mjs — the executor's argument tables (2.9.0; replaces arg-warnings.mjs).
//
// CI-018 Phase 1 only warned about an argument a tool doesn't define. From 2.9.0
// (core 4.3.0 part E §5, O25, CI-036) such an argument is refused with INVALID_ARGS,
// naming it, a suggestion and the arguments the tool takes. The check itself is the
// shared library's checkArgs (arg-check.js); this file holds OneDrive's tables.
//
// TOOL_ARGS must list every argument routeToolCall in exec.mjs reads for each tool, plus the
// CONTRACT_NOOP_ARGS below. tool-args.test.js checks it against exec.mjs, so they can't drift apart.

export const TOOL_ARGS = Object.freeze({
  aifs_read: ['path', 'encoding'],
  aifs_write: ['path', 'content', 'content_file', 'content_stdin', 'encoding', 'if_revision'],
  aifs_list: ['path', 'recursive'],
  aifs_exists: ['path'],
  aifs_stat: ['path'],
  aifs_delete: ['path'],
  aifs_copy: ['source', 'destination'],
  aifs_auth_status: [],
  aifs_authenticate: ['action', 'auth_code', 'force'],
  aifs_resolve_site: ['site_url'],
  // ref, plus the aliases routeToolCall coalesces into it
  aifs_resolve_identity: ['ref', 'email', 'subject', 'identity', 'upn', 'user', 'member', 'recipient'],
  aifs_share: ['path', 'subject', 'role', 'inherit'],
  aifs_unshare: ['path', 'subject'],
  aifs_get_permissions: ['path', 'include_inherited'],
  aifs_search: ['scope', 'name_contains', 'type', 'max_results'],
  aifs_transfer_ownership: ['path', 'new_owner'],
  aifs_write_batch: ['entries'],
  aifs_stat_batch: ['paths'],
});

// Arguments SPEC.md defines for the tool that this executor accepts but doesn't act on.
// They are valid, so they are never refused.
//   aifs_share.inherit            inherit:false is deprecated and ignored (decision 2026-06-15)
// (aifs_read.encoding left this list in 2.9.0: the read honours encoding "base64", C2 #19.)
export const CONTRACT_NOOP_ARGS = Object.freeze({
  aifs_share: ['inherit'],
});

// Keys an aifs_write_batch entry may carry (routeToolCall reads e.path, e.content,
// e.content_file, e.encoding). Entries never take content_stdin.
export const WRITE_BATCH_ENTRY_ARGS = Object.freeze(['path', 'content', 'content_file', 'encoding']);

// Arguments refused from 2.9.0 that an older core or collection version an org may still run
// sends (SD §5.3: warnings, not refusals, for one release). Survey 2026-12-08 (part E §5.5):
// none found. Each entry: tool -> [arg], with a comment naming the version that sends it.
// Remove all in NEXT_RELEASE.
export const WARN_ONLY_ARGS = Object.freeze({});
export const NEXT_RELEASE = 'onedrive 2.10.0';
