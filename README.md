# agent-index-filesystem-onedrive

Microsoft OneDrive and SharePoint adapter for the agent-index remote filesystem. Connects the `aifs_*` tool interface to OneDrive and SharePoint document libraries via the Microsoft Graph API.

## Overview

This adapter implements the `BackendAdapter` interface from `@agent-index/filesystem` against the Microsoft Graph API. It supports personal OneDrive, organizational OneDrive for Business, and SharePoint document libraries. Path-based access is native to the Graph API, so no ID resolution is needed (unlike the Google Drive adapter).

Members never interact with this package directly. The pre-built bundle is included in the bootstrap zip during org setup and runs as an on-demand exec process invoked by the shell wrapper.

## Features

- Personal OneDrive and OneDrive for Business support
- SharePoint document library support via site ID
- OAuth2 per-member authentication via Azure AD with automatic token refresh
- Path-based access via Microsoft Graph API
- All 9 `aifs_*` tools supported

## Connection Config

Set by the org admin during `create-org`:

| Field | Required | Description |
|---|---|---|
| `drive_id` | No | OneDrive or SharePoint document library drive ID. Omit for user's default drive. |
| `site_id` | No | SharePoint site ID. Required for SharePoint, omit for personal OneDrive. |
| `tenant_id` | Yes | Azure AD tenant ID for the org's Microsoft 365 tenant. |
| `client_id` | Yes | OAuth 2.0 application (client) ID from Azure AD app registration. |

## Addressing and sharing notes

- **Absolute paths** (`/shared/...`) address the configured drive (`site_id`/`drive_id`), or `/me/drive` when none is configured. They never fall back to another drive.
- **Bare id anchors** (`id:{itemId}[/rel]`) address the caller's own OneDrive (`/me/drive`). If the item is not there (404) and the connection has a configured `drive_id`, the adapter retries once on the configured drive and uses it for the rest of the call, so org items addressed by bare id (for example `id:{org_config_id}`) still resolve. `aifs_stat` `drive_id` reports the drive where the item was found.
- **Drive-qualified anchors** (`id:{driveId}:{itemId}[/rel]`) always address that drive, with no fallback.
- **`aifs_share` with an email outside the tenant** (domain not one of the tenant's verified domains) sends Graph's sharing invitation (`sendInvitation: true`) so the guest can redeem it. Tenant users get a silent grant (`sendInvitation: false`). The result includes `external` and `invitation_sent`.
- **Share errors:** `EXTERNAL_SHARE_BLOCKED` means the tenant or site sharing policy doesn't allow sharing outside the organization. Graph's own text is in `reason`, plus `graph_status` and `graph_code`. When Graph gives only a generic refusal (`sharingFailed` / "There was a problem sharing…") with no policy wording, the error also carries `policy_inferred: true` and its message says the external-sharing setting is the usual cause rather than a certain one (`policy_inferred` is `false` when Graph names the policy). `INVALID_SUBJECT` is used only for a malformed address or a tenant recipient that doesn't resolve. Any other failure is `BACKEND_ERROR` or `ACCESS_DENIED`, with Graph's status, error code, and message included.
- **`aifs_get_permissions` `inherited_from`** is filled from Graph's `inheritedFrom` (a known path, a logical path, or `id:{driveId}:{itemId}`) when Graph reports it. OneDrive and SharePoint often leave it out, for example for access through site membership. In that case it is `null`, which does not prove the grant is direct.

## Guarded writes

- OneDrive's guarded write (`if_revision`, the cTag from `aifs_stat`) is one conditional request: the item is read, and the upload carries `If-Match` with its eTag, so a write that lands first is refused (`REVISION_CONFLICT`, `stage: before_write`) and nothing is overwritten. A guarded write to a file that has been deleted since is a conflict (`reason: file_missing`); it is never recreated. An unguarded write to a missing file creates it as before.
- The rewrite after a failed size or end-marker check carries the tag of this call's own upload (guarded or not), so it never overwrites another save. A 412 whose content tag is still ours (only the eTag changed) is retried once with the new eTag.
- When another save landed after ours before the check, the item's version history decides (ours is the version whose `lastModifiedDateTime` and size equal our upload's): our version complete is success with `superseded_by`; our version torn, or not identifiable, is `REVISION_CONFLICT` `stage: verify` with `our_write_current: null` (guarded) or `AIFS_WRITE_VERIFY_FAILED` `superseded_before_retry` / `unverifiable` (unguarded). A changed tag with no newer version (SharePoint post-processing) is taken as the new baseline.
- **Files over 4 MB** go through an upload session, which checks `If-Match` when created but commits with "replace" when the last chunk arrives. The adapter re-reads the content tag just before the last chunk and cancels the session on a change (`reason: changed_during_upload`). After a guarded session commits, the version history is checked: if another version landed between the one checked and ours, it is put back as the current version (`restoreVersion`) after checking it is complete and that the head is still ours, and the write reports `REVISION_CONFLICT` `stage: after_write` with `restored` true / false / `"uncertain"` and `our_write_current` (with `true`, your change is already in the file: don't re-apply it). OneDrive has no pinning: versions are kept by the library's version settings. With versioning off, or when the history can't be read or doesn't identify the versions (none or several match ours by time and size, or same-second versions whose order the list can't settle), the write succeeds with `guard_check: "unconfirmed"`, and the one-request window at commit remains. Versions are ordered by their position in Graph's newest-first list, not by time (times are to the second). The windows that remain (decision 44 option c): between the commit and the restore (a second or two) readers see our version; a process killed between the commit and the after-check doesn't report the overwrite (the other version stays in the history); and `restoreVersion` has no `If-Match`, so a save between the head re-check and the restore gives `restored: "uncertain"`. An unguarded write is not checked.
- A refused create of a file or a folder is `ACCESS_DENIED` "You don't have permission to create files in {folder}." with `folder` and `action: "create"`; a 403 for throttling or quota is `BACKEND_ERROR` with its `reason`. `aifs_write_batch` failure entries carry the error's fields.

## Permission listings

`aifs_get_permissions` returns listing version 2 (`listing_version: 2`, shared library `permissions.js`, the same shape as Google Drive): `visible: true` with every entry, or `visible: false` with `reason` (`not_editor`: Graph returned nothing; `backend_refused`: Graph refused the listing; `incomplete_listing`: no owner, editor or full-control user, group or site group in it), `permissions: []` and what Graph did show under `partial_permissions`. `visible: false` means the sharing can't be seen, never that nobody has access. Entries carry `subject_type` (`user`, `group`, `site_group`, `link`, `anyone`), `backend_role` (Graph's roles) and `backend_role_name`, `inherited` (`true` when Graph names `inheritedFrom`, otherwise `null`: unknown), `inherited_from_id`, `inherited_from_drive_id` and `inherited_via`; the result carries `item_id`, `drive_id` and `parent`. `caller_can_edit` is `null` on OneDrive. Visibility is decided before `include_inherited: false` filters the entries.

## Argument checking, path cache, verbose output

- An argument a tool doesn't take is refused with `INVALID_ARGS`, naming it, a suggestion and the arguments the tool takes, before any configuration or network call (`src/tool-args.mjs`; the check is the shared library's). `aifs_share`'s `inherit` and `aifs_resolve_identity`'s aliases are accepted.
- `aifs_read` with `encoding: "base64"` always returns `base64:` followed by the base64 of the bytes.
- `{credential_store}/path-cache.json` is written only when it changed, belongs to one site library (`{site_id}|{drive_id}`), and expires 30 minutes after its first save, however often it is updated. The first call after the 2.9.0 update starts with an empty cache.
- `AIFS_VERBOSE=1` prints each Graph call (method, path, status, time), path-cache hits and misses, the anchor drive found for a bare `id:`, folders checked or created, the org-map prefix for each path, and a summary line, on stderr. Never a token or file content.

## Credentials stay on the member's device

- The member's sign-in lives in `.agent-index/credentials/onedrive.json` on their own computer. Only this executor reads it, and only when it runs on that computer. Never copy, read, upload or stage that folder anywhere else, and never run `aifs-exec` with a member's credentials in a cloud container or on another machine. If the executor can't run in a session, stop (core CLAUDE.md § "Important Constraints" and § "Bootstrap Protocol"; bug `20261118-68dff8bf-143550-c1a2`).
- **The refresh token rotates.** Every refresh returns a new refresh token and the old one stops working. A refresh therefore runs under a lock file (`onedrive.json.lock`). It is created atomically when absent and released by overwriting it with a `released` marker. Taking over a released, dead or stale lock writes a claim with a unique ticket, waits briefly, and proceeds only if the ticket is still there. After taking the lock the process re-reads the store and skips its own refresh only if another process saved a different, still-valid token, so two processes on the same computer never spend the same token.
- **`NOT_AUTHENTICATED` with `reason: "expired"`** after a refresh means Microsoft rejected the stored refresh token (`invalid_grant`): it was probably used somewhere else, or it was revoked or expired. The message says so plainly, and `refresh_detail` carries Microsoft's code. The member signs in again on this computer (`@ai:member-bootstrap`). `aifs_auth_status` reports the same reason.
- **`reason: "credential_lock_busy"`** (with `needs_auth: false`) in `aifs_auth_status` means another agent-index process on this computer held the credential lock for the whole wait. It is not a sign-in problem: try again; don't sign in again.
- **A busy or unreachable sign-in is not `expired`** (2.9.0). A renewal that fails is classified the same way as on Google Drive: `expired` only when Microsoft rejected the refresh token (`invalid_grant`); `network_error` for DNS, timeouts, resets, connect errors and a 5xx or 429 from the sign-in server; `tls_or_proxy_error` for a 407 or a certificate error; `credential_write_failed` when the renewed sign-in couldn't be saved, or the lock file couldn't be created (a read-only credential folder); `refresh_failed` for any other refusal (`invalid_client`, `unauthorized_client`). Only `expired` and `refresh_failed` set `needs_auth: true`. `aifs_auth_status` always reports `needs_auth` when not signed in, and adds `auth_reason` and `saved_identity` (the saved email), so a session carries on as that member instead of signing in again. Data operations report the same reasons as `NOT_AUTHENTICATED` with `needs_auth`.
- **A Graph 401 on a token that hasn't expired** (a revoke or a password reset) renews once and repeats the request; if Microsoft rejects the renewal, or the repeat is refused again, the error is the same plain "sign in again" message.

## Signing in

`aifs_authenticate` (2.9.0, through the shared library's sign-in flow):

- **`start`** returns a Microsoft sign-in link. The link carries a random `state` next to the PKCE challenge; the verifier and the `state` stay in this adapter's own files (`{tmp}/aifs-onedrive-pkce-{key}.json` first, `{credential_store}/onedrive-pkce.json` second), and the sign-in in progress is recorded in `{credential_store}/pending-auth.json`. A second `start` within 10 minutes returns the same link; `force: true` starts over.
- **In Cowork** (and CI or any sandbox) the member pastes the **whole** address from the browser's address bar (`http://localhost:3939/?code=...&state=...`) back as `auth_code` to `complete`. A bare code is refused (`whole_url_required`); an address from an earlier attempt or another computer is refused (`state_mismatch`) and the sign-in that is waiting is kept.
- **Elsewhere** (Claude Code on the member's own computer) `start` also starts a small listener on `127.0.0.1:3939` (this executor run with `--aifs-auth-listener`, detached) that catches the browser's reply, so nothing needs pasting (`status: awaiting_callback`); `complete` with no `auth_code` waits up to 20 seconds for it. The listener serves only its own sign-in, lives as long as the sign-in (10 minutes), and stops when it completes or is replaced. If port 3939 is held by something else, the sign-in falls back to the paste flow (`port_busy: true`).
- The listener writes diagnostics to `{project_dir}/.agent-index/auth-listener.log`: start, bind, foreign replies, completion and exit. It never holds a code, verifier, state or token, and it lies outside the credential folder, so it may be read freely.
- Responses carry `member_message` (the wording to show the member) and `message` (what the agent does next).

## Development

```bash
npm install              # Install dependencies
npm run build            # Bundle, checksum, and stamp adapter.json
npm run build:bundle     # esbuild only (no metadata stamp)
npm test                 # Run tests
```

The `npm run build` command produces `dist/aifs-exec.bundle.js` (a self-contained single-file exec bundle) and updates `adapter.json` with the build timestamp and checksum. Commit both files together.

## Repository Structure

```
├── adapter.json            # Adapter metadata, connection schema, build info
├── package.json            # Source dependencies and build scripts
├── scripts/
│   └── build.js            # Build pipeline (bundle + checksum + stamp)
├── src/
│   ├── index.js            # Entry point (MCP server)
│   ├── exec.mjs            # On-demand executor (and the sign-in listener)
│   ├── tool-args.mjs       # Argument tables for the argument check
│   ├── aifs-exec.sh        # Shell wrapper and --help
│   └── adapters/
│       └── onedrive.js     # BackendAdapter implementation
└── dist/
    ├── aifs-exec.bundle.js # Pre-built exec bundle (committed to repo)
    └── aifs-exec.sh        # Shell wrapper
```

## License

Proprietary — Copyright (c) 2026 Agent Index Inc. All rights reserved. See [LICENSE](LICENSE) for details.
