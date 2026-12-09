# agent-index-filesystem-onedrive — Changelog

Earlier versions are described in `adapter.json` `description`.

## [2.9.0] — <RELEASE_DATE> — sign-in reliability (c1a2), write safety, unknown arguments refused

Bundles shared library `@agent-index/filesystem` 2.4.0. Pairs with core 4.3.0; works with core 4.2.0 and 4.3.0: deploy the adapter, then publish 4.3.0 straight away.

### Added
- **Credential-store lock around token refresh (bug c1a2; Kallista Salak, `bd4115c`, `43c9a1c`).** Several sessions renewing at once spend the rotating refresh token once and all stay signed in; a lock that stays busy is `credential_lock_busy` with `needs_auth: false`, never `expired`; a rejected refresh token gives one plain "sign in again on this computer" message.
- **No-paste sign-in outside Cowork.** `aifs_authenticate start` also starts a local listener on port 3939 (the executor with `--aifs-auth-listener`) that picks up the browser's reply; `complete` with no `auth_code` waits up to 20 s for it. Cowork keeps the paste flow. Diagnostics, without secrets, in `.agent-index/auth-listener.log`.
- **`state` on every sign-in link**, kept next to the PKCE verifier in OneDrive's own files; the sign-in hooks of shared library 2.4.0 (`createSignIn`, `signInSecrets`, `exchangeCode`, `clearSignInSecrets`, `withCredentialLock`).
- **`aifs_auth_status`** reports `needs_auth` on every not-signed-in answer and adds `auth_reason` and `saved_identity` (shared library `authStatusResponse`).
- **Permission listing version 2** (`aifs_get_permissions`): `visible`, `reason`, `subject_type`, `backend_role`, `backend_role_name`, `inherited` (true or null), `inherited_from_id`, `inherited_from_drive_id`, `item_id`, `drive_id`, `parent`.
- **`aifs_read` honours `encoding: "base64"`** (always the `base64:` form).
- **`AIFS_VERBOSE`** traces Graph calls, path-cache hits and misses, the anchor drive, folders, org-map prefixes and a summary line.
- `adapter.json` feature flags: `permissions_listing_version`, `rejects_unknown_args`, `write_if_revision_after_check`, `read_supports_encoding_base64`.

### Changed
- **Refresh failures are classified** as on Google Drive: `expired` (rejected), `network_error` (including a 5xx or 429 from the sign-in server), `tls_or_proxy_error`, `credential_write_failed` (including a lock file that can't be created), `refresh_failed`; only `expired` and `refresh_failed` need a sign-in.
- **A Graph 401 on an unexpired token renews once and retries**; a rejected renewal or a second 401 gives the plain expired message.
- **`aifs_authenticate complete` accepts only the whole redirected address** (with `code` and `state`); a bare code is refused (`whole_url_required`); a stale or foreign address is refused (`state_mismatch`) and the waiting sign-in is kept. Responses carry `member_message`.
- **An argument a tool doesn't take is refused** with `INVALID_ARGS` (was a warning), before any configuration or network call; `src/tool-args.mjs` replaces `src/arg-warnings.mjs`.
- **The path cache** (shared library) is saved only when it changed, is scoped to the site library, and expires 30 minutes after its first save; the first call after the update starts empty.

### Fixed
- **A guarded write to a deleted file** is `REVISION_CONFLICT` `reason: file_missing`; it no longer recreates the file (finding 135 item 5).
- **Retries carry the current version tag** (finding 135 item 6): the rewrite after a failed size or end-marker check uses the tag of the call's own upload (no more false 412 conflicts) and never overwrites another save; eTag drift is retried once; a later save on top of a complete upload is success with `superseded_by`.
- **Uploads over 4 MB** re-check the version before the last chunk (`changed_during_upload`); a guarded one is checked against the version history after commit, and a version that slipped in is restored (`after_write` conflict, decision 44 option c).
- **A refused create** of a file or folder is `ACCESS_DENIED` "You don't have permission to create files in {folder}." (`action: "create"`); a throttling or quota 403 is `BACKEND_ERROR` with its reason; `aifs_write_batch` failure entries carry the error's fields (C2 #18).

### Known limitations
- Uploads over 4 MB: where versioning is off, or the version history can't be read or doesn't identify the versions, a save that lands in the one request between the last check and the commit is replaced (it stays in the version history where versioning is on); the write reports `guard_check: "unconfirmed"`.
- Between a guarded write's commit and the restore (a second or two) readers see our version; a process killed between the commit and the after-check doesn't report the overwrite (the other version stays in the history); `restoreVersion` has no `If-Match`, so a save between the head re-check and the restore gives `restored: "uncertain"`.
- Whether Graph re-checks `If-Match` when an upload session commits, and how its version list identifies our upload, are confirmed live (T-E5).
