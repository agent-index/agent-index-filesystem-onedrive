import { readFile, writeFile, mkdir, rm, open, stat } from 'node:fs/promises';
import { writeFileSync as fsWriteFileSync } from 'node:fs';
import { dirname, join, resolve as resolvePath } from 'node:path';
import { randomBytes, createHash, randomUUID } from 'node:crypto';
import { tmpdir } from 'node:os';
import {
  AifsError,
  FileNotFoundError,
  PathNotFoundError,
  AccessDeniedError,
  NotAuthenticatedError,
  NotEmptyError,
  AuthFailedError,
  BackendError,
  RevisionConflictError,
  NotImplementedError,
  NotProvisionedError,
  InvalidRoleError,
  InvalidSubjectError,
  InvalidScopeError,
  CreateDeniedError,
  classify403,
  errorReason,
} from '@agent-index/filesystem/errors';
// Subpath imports only: the package root also loads server.js and the MCP SDK, which made each
// exec process start ~300 ms slower (OneDrive review round 1, item 2).
import {
  classifyRefreshError,
  refreshNeedsAuth,
  classifyTokenResponse,
} from '@agent-index/filesystem/refresh-errors';
import { statesMatch } from '@agent-index/filesystem/states-match'; // not ./sign-in: that loads env.js and undici
import { stripDebugFields } from '@agent-index/filesystem/exec-util';
import { PathCache } from '@agent-index/filesystem/path-cache';
import { NO_TRACE } from '@agent-index/filesystem/trace';
import { listingVisible, listingHidden, hasOwnerOrEditor } from '@agent-index/filesystem/permissions';

/**
 * EXTERNAL_SHARE_BLOCKED — a share with a recipient OUTSIDE the tenant was
 * refused by the tenant/site external-sharing policy (finding 72). Distinct
 * from INVALID_SUBJECT: the address is a valid identity, the org just doesn't
 * allow sharing outside the organization. `reason` carries Graph's own message.
 * `policy_inferred: true` (finding 84) when Graph gave only a generic refusal
 * (sharingFailed / "problem sharing") with no policy wording — the policy is
 * the likely cause, not a certain one, so callers word it as "usually".
 */
// ─── Credential-store lock (bug 20261118-68dff8bf-143550-c1a2) ─────────
//
// The OneDrive refresh token rotates on every refresh: Microsoft returns a new one and the old one
// stops working. Two exec processes refreshing at once could each spend the same token and leave a
// dead one on disk. So a refresh runs under a lock file beside the credential file, and re-reads
// the store after taking it: if another process already refreshed, its tokens are used as they are.
// Atomic create when no lock file exists; release by overwriting with a "released" marker (Cowork
// blocks unlink); PID + per-process nonce. Taking over a released, dead or stale lock is an
// overwrite, which is NOT atomic: two processes can both see "released" and both write. So a
// takeover writes a claim with a unique ticket, waits CRED_LOCK_CONFIRM_MS, re-reads, and holds the
// lock only if its own ticket is still there; otherwise it goes back to waiting (Bill's review).
const CRED_LOCK_STALE_MS = 30_000;
const CRED_LOCK_POLL_MS = 100;
const CRED_LOCK_CONFIRM_MS = 150;
const CRED_LOCK_TIMEOUT_MS = 30_000;

/** Raised when the credential lock can't be taken in time. Not a sign-in problem (bug c1a2). */
export class CredentialLockBusyError extends BackendError {
  constructor(lockFile) {
    super(`Timed out waiting for the credential-store lock (${lockFile}). Another agent-index process `
      + 'on this computer is refreshing your sign-in. Try again in a moment; you do not need to sign in again.');
    this.details = { ...(this.details || {}), reason: 'credential_lock_busy', needs_auth: false };
  }
}
export const CRED_PROC_NONCE = randomUUID();
const _heldCredLocks = new Set();
let _credExitHandler = false;

function _credPidAlive(pid) {
  try { process.kill(pid, 0); return true; } catch (e) { return e.code === 'EPERM'; }
}

/** Whether a credential lock may be taken over: released, left by a dead process, or stale. */
export function credLockIsBreakable(info, now = Date.now()) {
  if (!info || typeof info !== 'object') return true;
  if (info.released === true) return true;
  if (info.pid === process.pid && info.nonce !== CRED_PROC_NONCE) return true;
  if (typeof info.pid === 'number' && info.pid !== process.pid && !_credPidAlive(info.pid)) return true;
  if (typeof info.ts !== 'number' || now - info.ts > CRED_LOCK_STALE_MS) return true;
  return false;
}

function _credReleaseMarker() {
  return JSON.stringify({ pid: process.pid, nonce: CRED_PROC_NONCE, ts: Date.now(), released: true });
}

function _installCredExitHandler() {
  if (_credExitHandler) return;
  _credExitHandler = true;
  process.on('exit', () => {
    for (const f of _heldCredLocks) { try { fsWriteFileSync(f, _credReleaseMarker()); } catch { /* best effort */ } }
    _heldCredLocks.clear();
  });
}

export class ExternalShareBlockedError extends AifsError {
  constructor(subject, path, graph = {}, opts = {}) {
    const inferred = opts.policyInferred === true;
    super(
      'EXTERNAL_SHARE_BLOCKED',
      inferred
        ? "Microsoft refused to share with someone outside the organization — usually the tenant's external-sharing setting (SharePoint admin center → Policies → Sharing)"
        : "Your organization's sharing settings don't allow sharing with people outside the organization",
      {
        path,
        subject,
        reason: graph.message || null,
        graph_status: graph.status ?? null,
        graph_code: graph.code || null,
        policy_inferred: inferred,
      }
    );
  }
}

/** Display names for Graph permission roles (backend_role_name, listing version 2). */
const GRAPH_ROLE_NAMES = Object.freeze({
  read: 'Can view',
  write: 'Can edit',
  owner: 'Owner',
  'sp.full control': 'Full control',
});

/** Basic syntactic email check (not deliverability — just "is this shaped like an address"). */
const EMAIL_RE = /^[^\s@]+@[^\s@]+\.[^\s@]+$/;

// ─── Platform-reliability helpers (parity with gdrive 2.6.0) ──────────

export const AIFS_SENTINEL = 'AIFS:FILE-END';

/**
 * Returns the sentinel encoding kind ('md' | 'hash' | 'slash' | 'json') if
 * the content's last non-whitespace text is a recognized AIFS:FILE-END
 * marker, else null. Binary ("base64:") content is never sentinel-checked.
 */
export function detectSentinel(content) {
  if (typeof content !== 'string' || content.length === 0) return null;
  if (content.startsWith('base64:')) return null;
  const tail = content.slice(-400).replace(/\s+$/, '');
  if (tail.endsWith(`<!-- ${AIFS_SENTINEL} -->`)) return 'md';
  if (tail.endsWith(`// ${AIFS_SENTINEL}`)) return 'slash';
  if (tail.endsWith(`# ${AIFS_SENTINEL}`)) return 'hash';
  if (/"_file_end"\s*:\s*"AIFS:FILE-END"\s*[}\]\s]*$/.test(tail)) return 'json';
  return null;
}

export const aifsSleep = (ms) => new Promise((resolve) => setTimeout(resolve, ms));
export const READ_RETRY_BACKOFF_MS = [500, 1000, 2000];

/** Simple-upload ceiling. Graph requires an upload session above ~4 MB. */
const SIMPLE_UPLOAD_MAX_BYTES = 4 * 1024 * 1024;
/** Upload-session chunk size — must be a multiple of 320 KiB per Graph. */
const UPLOAD_CHUNK_BYTES = 5 * 320 * 1024; // 1600 KiB

const GRAPH_ROOT = 'https://graph.microsoft.com/v1.0';
const REDIRECT_URI = 'http://localhost:3939/'; // matches the registered app (single-tenant public client)
// User.Read.All (delegated, admin-consent-required) is needed by resolveIdentity:
// GET /users/{id} and the $filter on proxyAddresses both require directory read,
// which plain User.Read ("read your OWN profile") does NOT grant. Without it the
// identitymap resolver 403s on every lookup (bug 20260620-8d20ea22-identityperm).
const SCOPES = 'User.Read User.Read.All Files.ReadWrite.All Sites.ReadWrite.All offline_access';

/** How long a stored PKCE pair may be reused by a non-fresh createSignIn (a sign-in's lifetime). */
const PKCE_FRESH_MS = 10 * 60 * 1000;

/**
 * The plain message for a sign-in Microsoft rejected (bug c1a2): a refresh token that
 * was refused (invalid_grant), and a Graph 401 that a renewal didn't fix (part A §4.4).
 */
export const REJECTED_SIGN_IN_MESSAGE = 'Not authenticated: expired. Microsoft rejected your saved agent-index sign-in. It was probably '
  + 'replaced (for example, used somewhere else) or revoked. Sign in again on this computer with '
  + '@ai:member-bootstrap. Never copy your sign-in to another machine.';

/** NOT_AUTHENTICATED / expired with the plain message; refresh_reason 'expired', needs_auth true. */
function rejectedSignInError(refreshDetail) {
  const e = new NotAuthenticatedError('expired');
  e.message = REJECTED_SIGN_IN_MESSAGE;
  e.details.refresh_reason = 'expired';
  e.details.needs_auth = true;
  if (refreshDetail) e.details.refresh_detail = refreshDetail;
  return e;
}

// ─── Write-safety messages (core 4.3.0 part E §3.2, §3.5, §4.1, §4.2) ────

const FILE_MISSING_MSG = (path) => `Revision mismatch at path: ${path}. The file no longer exists (deleted or moved to the trash since you read it). Re-read, re-apply changes, and retry.`;
const RESTORED_MSG = (path) => `Revision mismatch at path: ${path}. Another write landed just before yours; its version has been put back as the current one. Re-read, re-apply changes, and retry.`;

/** A version's (or upload response's) lastModifiedDateTime in ms; NaN when absent. */
function versionTime(v) {
  return Date.parse(v?.lastModifiedDateTime ?? '');
}

/** A version id "major.minor" ("3.0", "512.1") as a comparable number; null for any other id. */
function versionNumber(v) {
  const m = /^(\d+)\.(\d+)$/.exec(String(v?.id ?? ''));
  return m ? Number(m[1]) * 1e6 + Number(m[2]) : null;
}

/** Who saved a version (Graph lastModifiedBy), or null. */
function versionAuthor(v) {
  const u = v?.lastModifiedBy?.user || {};
  return u.email || u.displayName || null;
}

function utcWhen(iso) {
  const d = new Date(iso);
  if (!iso || Number.isNaN(d.getTime())) return 'an unknown time';
  return `${d.toISOString().slice(0, 16).replace('T', ' ')} UTC`;
}

const NOT_RESTORED_MSG = ({ path, who, when, reason, other, current }) => {
  const head = current === true
    ? `Your change to ${path} was saved, but it replaced a version ${who} saved at ${when}, which couldn't be put back automatically (${reason}). Don't make your change again: it is already in the file.`
    : `Your change to ${path} may already be in the file; read it before doing anything else. It replaced a version ${who} saved at ${when}, which couldn't be put back automatically (${reason}).`;
  return `${head} The other version is kept in the file's version history (version ${other}); open the file in OneDrive or SharePoint, choose Version history, and restore it, or merge its content into the current file.`;
};

const SLIPPED_MSG = ({ path, who, slipped, ours }) => `The current version of ${path} is ${who}'s earlier version, which was put back; another save landed while that happened (${slipped.length} version(s), kept in the file's version history: ${slipped.join(', ')}), and your version is kept there too (version ${ours}). Those versions may already contain your change: read them and merge into the current file rather than making your change again.`;

// Unguarded "superseded" verify error; same wording as gdrive (review round 2, item 2).
const SUPERSEDED_MSG = (path, reason) => (reason === 'unverifiable'
  ? `write: the upload to ${path} couldn't be confirmed complete, and another write replaced it before it could be checked or retried, so it wasn't retried over that write. Re-read ${path} before writing again.`
  : `write: the upload to ${path} was incomplete, and another write replaced it before it could be retried, so it wasn't retried over that write. Re-read ${path} before writing again.`);

// Guarded "superseded" conflict message; same wording as gdrive (review round 2, item 2).
const GUARDED_SUPERSEDED_MSG = (path, reason) => `Your write to ${path} may not have been saved completely, and another write replaced it before it could be retried (${reason}). Read ${path} before doing anything else, and re-apply your change only if it is missing.`;

/**
 * Microsoft OneDrive / SharePoint backend adapter for the AIFS MCP server.
 *
 * Uses the Microsoft Graph driveItem API. Unlike Google Drive (ID-only), Graph
 * supports path-addressing natively — `/drives/{id}/root:/path:` and
 * `/drives/{id}/items/{id}:/rel:` — so this adapter resolves logical AIFS paths
 * directly to Graph addresses without a path->ID walk.
 *
 * Addressing convention (core-ops phase):
 *   - Absolute paths (`/shared/...`)  -> the org-remote SharePoint document
 *     library (the configured site_id/drive_id), or the user's default drive.
 *   - `id:{itemId}/rel` ID anchors    -> the member's OWN OneDrive (`/me/drive`),
 *     for member-space addressing where the caller is granted but cannot
 *     enumerate from a root (standards section "Addressing"). When the
 *     connection has a configured drive (drive_id) and the item is NOT on
 *     /me/drive (404), the bare anchor is retried once against the configured
 *     site drive and pinned there for the process (finding 63) — so org items
 *     addressed by bare id (org-config, collection dirs) still resolve. Never
 *     the other way: absolute paths always stay on the configured drive.
 *   - `id:{driveId}:{itemId}/rel`     -> that drive, no fallback (cross-drive).
 *
 * Connection config (agent-index.json -> remote_filesystem.connection):
 *   { "tenant_id", "client_id", "site_id"?, "drive_id"? }   — NO client_secret.
 *
 * Auth: single-tenant public client, OAuth auth-code + PKCE, loopback
 * redirect, no secret. Requires "Allow public client flows = Yes" on the app.
 */
export class OneDriveAdapter {
  constructor() {
    this.connection = null;
    this.credentialPath = null;
    this.pkcePath = null;
    this.pkceTmpPath = null;
    this.tokens = null;
    this._ownDriveOk = false; // cached: member's own OneDrive confirmed provisioned
    // path cache: normalized logical path -> { id, type, etag, ctag }. The executor
    // replaces it with the saved one (library path-cache.js, 2.9.0).
    this.pathCache = new PathCache();
    // Sign-in hooks for the shared library's sign-in flow (part A §2.6.1).
    this.signInProvider = { backend: 'onedrive', service: 'OneDrive', account: 'Microsoft' };
    // Verbose trace (part E §4.6); a no-op until the executor calls setTrace.
    this._trace = NO_TRACE;
    // bare id-anchor itemId -> drive base it was found on ('/me/drive' or the
    // configured drive base); filled by _resolveAnchorDrive (finding 63).
    this._anchorBase = new Map();
    this._tenantDomains = undefined; // cached verified tenant domains (finding 72)
  }

  async initialize(connection, credentialStore) {
    this.connection = connection;

    if (!connection.client_id) {
      throw new BackendError('OneDrive connection config missing "client_id"');
    }
    if (!connection.tenant_id) {
      throw new BackendError('OneDrive connection config missing "tenant_id"');
    }
    // Public client by design — a secret means the app was mis-registered as a
    // confidential client. Fail loud (tech-design D1 / dev-environment finding).
    if (connection.client_secret) {
      throw new BackendError(
        'OneDrive connection carries a "client_secret", but this adapter is a public client ' +
        '(PKCE, no secret). Remove client_secret and register the app with "Allow public client flows = Yes".'
      );
    }

    this.credentialPath = join(credentialStore, 'onedrive.json');
    // PKCE verifier (and, from 2.9.0, the sign-in's state) persistence between the
    // separate-process start/complete auth invocations. PRIMARY is a sandbox-local tmp path (shared across exec
    // processes in the same sandbox, NOT subject to the workspace-mount
    // write-then-immediate-read race that lost the verifier in ms-install-4 —
    // bug 20260615-8d20ea22-pkcerestart). The workspace path is kept as a
    // fallback for environments where tmp isn't shared. Keyed by tenant+client
    // so concurrent installs in one sandbox don't collide. See startAuth/completeAuth.
    this.pkcePath = join(credentialStore, 'onedrive-pkce.json');
    // Keyed by install too (finding 116): two installs on one tenant (an admin and a member)
    // share a sandbox /tmp in Cowork and must not share a verifier.
    const pkceKey = createHash('sha256').update(`${connection.tenant_id}:${connection.client_id}:${resolvePath(credentialStore)}`).digest('hex').slice(0, 16);
    this.pkceTmpPath = join(tmpdir(), `aifs-onedrive-pkce-${pkceKey}.json`);
    try {
      this.tokens = JSON.parse(await readFile(this.credentialPath, 'utf-8'));
    } catch {
      this.tokens = null;
    }
  }

  // ─── Auth ──────────────────────────────────────────────────────────

  async getAuthStatus() {
    const base = { backend: 'onedrive' };
    if (!this.tokens || !this.tokens.access_token) {
      return { authenticated: false, ...base, reason: 'no_credential', needs_auth: true };
    }
    if (this.tokens.expires_at && this.tokens.expires_at < Date.now()) {
      if (this.tokens.refresh_token) {
        try {
          await this._refreshToken();
          return {
            authenticated: true, ...base,
            user_identity: await this._getUserEmail(),
            expires_at: new Date(this.tokens.expires_at).toISOString(),
          };
        } catch (e) {
          // A busy credential lock is not a sign-in problem: never report it as expired, and say
          // needs_auth: false so the session doesn't re-authenticate (bug c1a2 review).
          if (e instanceof CredentialLockBusyError) {
            return { authenticated: false, ...base, reason: 'credential_lock_busy', needs_auth: false, detail: e.message };
          }
          // A classified refresh failure (2.9.0, part A §4.3): rejected (expired, refresh_failed)
          // needs a sign-in; busy or unreachable (network_error, tls_or_proxy_error,
          // credential_write_failed) does not. Kallista's rejected-sign-in error carries
          // refresh_reason 'expired' and the plain message.
          if (e && e.code === 'NOT_AUTHENTICATED' && e.details && e.details.refresh_reason) {
            return {
              authenticated: false, ...base,
              reason: e.details.refresh_reason,
              needs_auth: e.details.needs_auth ?? refreshNeedsAuth(e.details.refresh_reason),
              detail: e.message,
            };
          }
          const reason = classifyRefreshError(e);
          return { authenticated: false, ...base, reason, needs_auth: refreshNeedsAuth(reason), detail: e?.message || String(e) };
        }
      }
      return { authenticated: false, ...base, reason: 'expired', needs_auth: true };
    }
    return {
      authenticated: true, ...base,
      user_identity: await this._getUserEmail(),
      expires_at: this.tokens.expires_at
        ? new Date(this.tokens.expires_at).toISOString() : undefined,
    };
  }

  /** The authorize URL for a PKCE verifier and the sign-in's state (2.9.0: state added). */
  _authUrl(verifier, state) {
    const codeChallenge = createHash('sha256').update(verifier).digest('base64url');
    const params = new URLSearchParams({
      client_id: this.connection.client_id,
      response_type: 'code',
      redirect_uri: REDIRECT_URI,
      scope: SCOPES,
      code_challenge: codeChallenge,
      code_challenge_method: 'S256',
      prompt: 'select_account',
    });
    if (state) params.set('state', state);
    const tenant = this.connection.tenant_id; // single-tenant
    return `https://login.microsoftonline.com/${tenant}/oauth2/v2.0/authorize?${params.toString()}`;
  }

  /** PKCE verifier persistence paths: sandbox-local tmp first (reliable across
   *  exec processes), workspace second (fallback). */
  _pkcePaths() {
    return [this.pkceTmpPath, this.pkcePath].filter(Boolean);
  }

  /** Persist the verifier and the sign-in's state to every path (best-effort). Returns true if any write landed. */
  async _persistVerifier(verifier, state) {
    const payload = JSON.stringify({ code_verifier: verifier, state: state || null, created: Date.now() });
    let wrote = false;
    for (const p of this._pkcePaths()) {
      try {
        await mkdir(dirname(p), { recursive: true });
        await writeFile(p, payload, 'utf-8');
        wrote = true;
      } catch (err) {
        console.error(`[aifs] Warning: could not persist PKCE verifier to ${p}: ${err.message}`);
      }
    }
    return wrote;
  }

  /** Read the persisted verifier from the first path that has a valid one. */
  async _readVerifier() {
    for (const p of this._pkcePaths()) {
      try {
        const v = JSON.parse(await readFile(p, 'utf-8'));
        if (v?.code_verifier) return v;
      } catch { /* try next path */ }
    }
    return null;
  }

  /** Remove the persisted verifier from all paths (post-completion cleanup).
   *  The Cowork mount can refuse deletes (finding 83), so when a file survives the
   *  delete it is overwritten with an empty, expired record that _readVerifier and
   *  startAuth ignore (finding 116: a used verifier was being reused). */
  async _clearVerifier() {
    const removeFile = this._removeFile || ((p) => rm(p, { force: true }));
    for (const p of this._pkcePaths()) {
      try { await removeFile(p); } catch { /* fall through to the overwrite */ }
      let survived = false;
      try { await readFile(p, 'utf-8'); survived = true; } catch { /* gone */ }
      if (survived) {
        try { await writeFile(p, JSON.stringify({ code_verifier: null, state: null, created: 0 }), 'utf-8'); } catch { /* */ }
      }
    }
  }

  // ─── Sign-in hooks (2.9.0; part A §2.6.1, §4.5) ─────────────────────
  //
  // The shared library's startSignIn / completeSignIn / runAuthListener drive the
  // sign-in; this adapter supplies only what is Microsoft-specific. The PKCE
  // verifier stays in OneDrive's own files (tmp first, workspace second;
  // pkcerestart), which now also hold the sign-in's state.

  /**
   * Make (or, unless fresh, reuse) the PKCE pair for a sign-in.
   * pkcerestart (bug 20260615-8d20ea22-pkcerestart): the pair is persisted to a
   * sandbox-local tmp path first so it survives between the separate start/complete
   * (and listener) processes. A non-fresh call reuses a stored pair under 10 minutes
   * old that carries a state (an old-format pair without one is never reused);
   * otherwise a new verifier and the given state are stored.
   * Returns { auth_url, state } (the state actually in the URL; no verifier).
   */
  async createSignIn({ fresh = false, state } = {}) {
    let verifier = null;
    let useState = null;
    if (!fresh) {
      const existing = await this._readVerifier();
      if (existing?.code_verifier && typeof existing.state === 'string' && existing.state
          && existing.created && (Date.now() - existing.created) < PKCE_FRESH_MS) {
        verifier = existing.code_verifier;
        useState = existing.state;
      }
    }
    if (!verifier) {
      verifier = randomBytes(32).toString('base64url');
      useState = state || randomBytes(32).toString('base64url');
      await this._persistVerifier(verifier, useState);
    }
    return { auth_url: this._authUrl(verifier, useState), state: useState };
  }

  /**
   * The secrets for a pending sign-in record: { state, code_verifier } from OneDrive's
   * own files (tmp first, then workspace), only when the stored state equals the
   * record's; otherwise null (two starts racing can leave the record naming one
   * sign-in and the files the other; null makes the next start fresh).
   */
  async signInSecrets(record) {
    const want = record?.state;
    if (typeof want !== 'string' || !want) return null;
    for (const p of this._pkcePaths()) {
      let v = null;
      try { v = JSON.parse(await readFile(p, 'utf-8')); } catch { continue; }
      if (v?.code_verifier && typeof v.state === 'string' && statesMatch(v.state, want)) {
        return { state: v.state, code_verifier: v.code_verifier };
      }
    }
    return null;
  }

  /** Remove the stored PKCE pair (verifier and state) from both files. */
  async clearSignInSecrets() {
    await this._clearVerifier();
  }

  /** The credential-store lock, for the library's exchange (not re-entrant). */
  async withCredentialLock(fn) {
    return this._withCredentialLock(fn);
  }

  /** Replaced in 2.9.0 by the executor's aifs_authenticate (library startSignIn). */
  async startAuth() {
    throw new AifsError('INVALID_ARGS', 'startAuth is no longer used: sign in with the executor\'s aifs_authenticate (action "start").', {});
  }

  /** Replaced in 2.9.0 by the executor's aifs_authenticate (library completeSignIn). */
  async completeAuth() {
    throw new AifsError('INVALID_ARGS', 'completeAuth is no longer used: sign in with the executor\'s aifs_authenticate (action "complete").', {});
  }

  /**
   * Exchange an authorization code for tokens and save them (part A §4.5). The
   * library calls this with the credential lock already held, so it never takes
   * the lock: the store is written with the plain _writeCredential, and the /me
   * lookup skips the 401 renew-and-retry (noAuthRetry), which would wait on the
   * same lock. Returns { user_identity }.
   */
  async exchangeCode({ code, code_verifier } = {}) {
    if (!code) throw new AuthFailedError('No authorization code provided');
    if (!code_verifier) {
      throw new AuthFailedError(
        'Missing PKCE verifier. Start the sign-in again (aifs_authenticate action "start") and use the new link.'
      );
    }
    const verifier = code_verifier;
    const authCode = code;
    const tenant = this.connection.tenant_id;
    const tokenUrl = `https://login.microsoftonline.com/${tenant}/oauth2/v2.0/token`;
    const body = new URLSearchParams({
      client_id: this.connection.client_id,
      grant_type: 'authorization_code',
      code: authCode,
      redirect_uri: REDIRECT_URI,
      code_verifier: verifier,
      scope: SCOPES,
    });

    const res = await fetch(tokenUrl, {
      method: 'POST',
      headers: { 'Content-Type': 'application/x-www-form-urlencoded' },
      body: body.toString(),
    });
    if (!res.ok) {
      const err = await res.json().catch(() => ({}));
      const desc = err.error_description || err.error || res.statusText;
      if (/AADSTS7000218|public client|client_assertion|client_secret/i.test(desc)) {
        throw new AuthFailedError(
          'Token exchange failed: the app rejected the public-client (no-secret) flow. ' +
          'Enable "Allow public client flows = Yes" on the app registration (Entra -> App registrations -> ' +
          'your app -> Authentication -> Advanced settings).',
          { retryable: false }
        );
      }
      if (err.error === 'invalid_grant' || /expired|invalid_grant|redeemed/i.test(desc)) {
        throw new AuthFailedError(
          'The authorization code expired or was already used (codes are single-use). Open the same sign-in link again and paste the new address.',
          { retryable: true }
        );
      }
      throw new AuthFailedError(`Token exchange failed: ${desc}`);
    }

    const data = await res.json();
    this.tokens = {
      access_token: data.access_token,
      refresh_token: data.refresh_token,
      expires_at: Date.now() + data.expires_in * 1000,
    };
    // Plain write: the library already holds the credential lock (part A §2.6.1 lock rule).
    await this._writeCredential(this.tokens);
    const email = await this._getUserEmail({ noAuthRetry: true });
    return { user_identity: email };
  }

  // ─── Org path seeding (CI-025, 2.8.0) ───────────────────────────────

  /**
   * Seed from the org map (shared library org-map.js). Plain paths already
   * resolve on OneDrive, so paths are left alone. The org's own item ids are
   * registered on the configured site drive, so a bare `id:{item}` for an org
   * item resolves there directly instead of probing the member's own drive
   * first (finding 63; technical design §2.6).
   */
  seedOrgPrefixes(prefixes) {
    if (!prefixes || typeof prefixes !== 'object') return;
    const configured = this._configuredDriveBase();
    if (!configured || configured === '/me/drive') return;
    for (const entry of Object.values(prefixes)) {
      if (entry && entry.id && !this._anchorBase.has(entry.id)) this._anchorBase.set(entry.id, configured);
    }
  }

  // ─── File operations ─────────────────────────────────────────────────

  /**
   * Read a file. opts.encoding 'base64' (2.9.0, C2 #19) always returns 'base64:' + the
   * base64 of the bytes (same form as gdrive); other values are ignored. Without it,
   * text comes back as text and content containing NUL in the base64: form.
   */
  async read(path, opts = {}) {
    await this._ensureAuth();
    await this._guardOwnDrive(path);
    const addr = this._addr(path);

    const fetchBuffer = async () => {
      const res = await this._graph(addr.content, { rawResponse: true });
      return Buffer.from(await res.arrayBuffer());
    };

    try {
      let buffer = await fetchBuffer();

      // flakyread parity: never return empty for a file metadata says is non-empty.
      if (buffer.length === 0) {
        let declaredSize = 0;
        try {
          const metaRes = await this._graph(`${addr.meta}?$select=size`);
          declaredSize = Number((await metaRes.json())?.size ?? 0);
        } catch { /* treat as genuinely empty */ }
        if (declaredSize > 0) {
          for (const delay of READ_RETRY_BACKOFF_MS) {
            await aifsSleep(delay);
            buffer = await fetchBuffer();
            if (buffer.length > 0) break;
          }
          if (buffer.length === 0) {
            throw new AifsError(
              'AIFS_READ_UNRELIABLE',
              `read: backend returned empty content for "${path}" but metadata reports ${declaredSize} bytes ` +
              `(retried ${READ_RETRY_BACKOFF_MS.length}x). Transient backend failure — retry; do NOT treat as empty.`,
              { path, declared_size: declaredSize, retries: READ_RETRY_BACKOFF_MS.length }
            );
          }
        }
      }

      // CI-025 (2.8.0): size check on non-empty reads (parity with gdrive's 2.11.6
      // read check, size only). A short body is re-read with backoff, then fails
      // AIFS_READ_UNRELIABLE (reason size_mismatch). A failed metadata call skips
      // the check; it never fails a read that succeeded.
      if (buffer.length > 0) {
        const metaSize = async () => {
          try {
            const r = await this._graph(`${addr.meta}?$select=size`);
            const n = (await r.json())?.size;
            return typeof n === 'number' ? n : null;
          } catch { return null; }
        };
        let declared = await metaSize();
        if (declared !== null && declared !== buffer.length) {
          for (const delay of READ_RETRY_BACKOFF_MS) {
            await aifsSleep(delay);
            buffer = await fetchBuffer();
            declared = await metaSize();
            if (declared === null || declared === buffer.length) break;
          }
          if (declared !== null && declared !== buffer.length) {
            throw new AifsError(
              'AIFS_READ_UNRELIABLE',
              `read: content returned for "${path}" doesn't match the file's current size (got ${buffer.length} bytes, ` +
              `metadata reports ${declared}; retried ${READ_RETRY_BACKOFF_MS.length}x). Stale or incomplete read — retry; do NOT use this content.`,
              { path, reason: 'size_mismatch', declared_size: declared, received_size: buffer.length, retries: READ_RETRY_BACKOFF_MS.length }
            );
          }
        }
      }

      if (opts && opts.encoding === 'base64') return 'base64:' + buffer.toString('base64');
      const text = buffer.toString('utf-8');
      if (text.includes('\0')) return 'base64:' + buffer.toString('base64');
      return text;
    } catch (err) {
      if (err instanceof AifsError) throw err;
      this._handleGraphError(err, path);
    }
  }

  /**
   * Write a file (2.9.0 write safety, core 4.3.0 part E §4.1-§4.2):
   *   - Guarded (options.ifRevision = the cTag the caller read): the item is read first;
   *     a deleted item is REVISION_CONFLICT reason file_missing (nothing recreated), a
   *     different cTag a before_write conflict; the PUT (or upload session) carries
   *     If-Match: eTag, and a 412 is a before_write conflict.
   *   - Rewrites after a failed size or end-marker check carry If-Match with the tag of
   *     this call's last upload (guarded or not); a 412 whose cTag is still ours (eTag
   *     drift) refreshes the tag and retries once, otherwise our torn upload was
   *     superseded: never rewritten over (verify conflict / superseded_before_retry).
   *   - When the head's cTag isn't our upload's, the item's versions decide: a newer
   *     version on top of our complete one is success with superseded_by; ours torn or
   *     not identifiable is a verify conflict (our_write_current null) or
   *     AIFS_WRITE_VERIFY_FAILED; no newer version is drift (tags re-baselined).
   *   - Upload sessions (> 4 MB) of a guarded write or a rewrite re-check the cTag before
   *     the last chunk and cancel on a change (changed_during_upload); a guarded one is
   *     checked after commit against the versions list and a version that slipped in is
   *     restored (decision 44 option c), else guard_check "unconfirmed".
   *   - A refused create (403) of the file or a parent folder is ACCESS_DENIED with
   *     action "create" (CreateDeniedError).
   * Returns { revision, guard_check?, superseded_by? }.
   */
  async write(path, content, options = {}) {
    await this._ensureAuth();
    await this._guardOwnDrive(path);
    const addr = this._addr(path);
    const guarded = !!options.ifRevision;
    const ifRevision = guarded ? options.ifRevision : undefined;
    const parentPath = this._parentPath(path);
    const base = this._driveBaseFor(path);

    const isBinary = content.startsWith('base64:');
    const payload = isBinary ? Buffer.from(content.slice(7), 'base64') : Buffer.from(content, 'utf-8');
    const contentType = isBinary ? 'application/octet-stream' : 'text/plain';
    const sentinelKind = detectSentinel(content);
    const large = payload.length > SIMPLE_UPLOAD_MAX_BYTES;

    let checked = null;      // the version a guarded write checked: { cTag, eTag, size, lastModifiedDateTime }
    let ours = null;         // this call's last upload: { id, cTag, eTag, size, lastModifiedDateTime }
    let supersededBy = null; // the head's cTag when a later write landed on top of our complete one
    let unconfirmed = false; // a guarded upload session's after-commit check couldn't be confirmed

    // The conflict or verify error for "our upload was superseded" (part E §3.5, §4.2).
    const supersededError = (headCTag, reason) => (guarded
      ? new RevisionConflictError(path, ifRevision, headCTag ?? null, {
        stage: 'verify', reason, our_revision: ours?.cTag ?? null, our_write_current: null,
        message: GUARDED_SUPERSEDED_MSG(path, reason),
      })
      : new AifsError('AIFS_WRITE_VERIFY_FAILED', SUPERSEDED_MSG(path, reason), {
        path,
        reason: reason === 'unverifiable' ? 'unverifiable' : 'superseded_before_retry',
        our_revision: ours?.cTag ?? null,
        current_revision: headCTag ?? null,
      }));

    // One upload (simple PUT, or a session above 4 MB) with an optional If-Match.
    const upload = async (ifMatch, { rewrite }) => {
      if (large) {
        const startCTag = rewrite ? ours?.cTag : checked?.cTag;
        const beforeLastChunk = (guarded || rewrite) && startCTag
          ? async () => {
            let now = null;
            try { now = await this._metaTags(addr); } catch { now = null; } // can't tell: commit (after-check covers guarded)
            if (now?.cTag && now.cTag !== startCTag) {
              throw rewrite
                ? supersededError(now.cTag, 'torn_then_superseded')
                : new RevisionConflictError(path, ifRevision, now.cTag, { stage: 'before_write', reason: 'changed_during_upload' });
            }
          }
          : null;
        return this._uploadLarge(addr, payload, ifMatch, { beforeLastChunk });
      }
      const headers = { 'Content-Type': contentType };
      if (ifMatch) headers['if-match'] = ifMatch;
      const res = await this._graph(addr.content, { method: 'PUT', headers, body: payload });
      return res.json();
    };

    // Record an upload's response as ours; a session's last chunk can come back without a
    // body, so missing tags are read with one GET (a small gap, documented).
    const adopt = async (item) => {
      const it = item && typeof item === 'object' ? item : {};
      let m = {};
      if (!it.id || !it.cTag || !it.eTag) {
        try { m = (await this._metaTags(addr, 'id,cTag,eTag,size,lastModifiedDateTime')) || {}; } catch { m = {}; }
      }
      ours = {
        id: it.id ?? m.id ?? ours?.id ?? null,
        cTag: it.cTag ?? m.cTag ?? null,
        eTag: it.eTag ?? m.eTag ?? null,
        size: typeof it.size === 'number' ? it.size : m.size,
        lastModifiedDateTime: it.lastModifiedDateTime ?? m.lastModifiedDateTime ?? null,
      };
    };

    try {
      // Ensure parent directories exist — Graph does NOT auto-create them on a
      // path-addressed PUT (it 404s). Inside the try (2.9.0), so a refused folder
      // create is ACCESS_DENIED with action "create".
      await this._ensureDir(parentPath);

      // Revision-aware write (O1 = cTag): compare current cTag to ifRevision,
      // then PUT with If-Match: eTag as a backend backstop.
      if (guarded) {
        let metaRes;
        try {
          metaRes = await this._graph(`${addr.meta}?$select=id,cTag,eTag,size,lastModifiedDateTime`, { allowNotFound: true });
        } catch (err) {
          this._handleGraphError(err, path);
        }
        if (metaRes.status === 404) {
          // finding 135 item 5 (E2): a guarded write to a deleted file is a conflict, never a create.
          throw new RevisionConflictError(path, ifRevision, null, {
            stage: 'before_write', reason: 'file_missing', message: FILE_MISSING_MSG(path),
          });
        }
        const meta = await metaRes.json();
        const currentRevision = meta.cTag || null;
        if (currentRevision !== ifRevision) {
          throw new RevisionConflictError(path, ifRevision, currentRevision, { stage: 'before_write' });
        }
        checked = {
          cTag: currentRevision, eTag: meta.eTag || null,
          size: meta.size, lastModifiedDateTime: meta.lastModifiedDateTime ?? null,
        };
      }

      let item;
      try {
        item = await upload(checked?.eTag || null, { rewrite: false });
      } catch (err) {
        if (err instanceof AifsError) throw err;
        const status = err.status || err.response?.status;
        if (status === 412) {
          // Another write landed between our check and our PUT: nothing was overwritten.
          throw new RevisionConflictError(path, ifRevision, await this._currentCTag(addr), { stage: 'before_write' });
        }
        if (status === 403 && classify403(err) === 'permission') {
          const existed = guarded ? true : !!(await this._statRaw(path));
          if (!existed) throw new CreateDeniedError(parentPath, path);
          throw new AccessDeniedError(path);
        }
        throw err;
      }
      await adopt(item);
      if (guarded && large) {
        if ((await this._afterCommitCheck({ path, addr, base, ifRevision, checked, ours, content })) === 'unconfirmed') unconfirmed = true;
      }

      // Universal integrity check (bug 20260614-8d20ea22-writeverify): every
      // write is verified by size — not just sentinel-bearing files. The PUT /
      // upload-session response carries the stored byte count, so this is free
      // and catches truncated / partial uploads for ALL content (config, JSON,
      // binaries). The sentinel re-read below is the opt-in stronger tail check.
      if (item && typeof item.size === 'number' && item.size !== payload.length) {
        throw new AifsError(
          'AIFS_WRITE_VERIFY_FAILED',
          `write: sent ${payload.length} bytes to "${path}" but the backend stored ${item.size} — ` +
          `the upload was truncated or partial; do not trust the remote copy, re-write from source.`,
          { path, expected_bytes: payload.length, actual_bytes: item.size }
        );
      }

      // Durable committed-size read-back (M2, collectionjson-tornwrite, C.1.3.4 — HIGH).
      // The check above trusts item.size from the PUT/upload RESPONSE (write-time
      // metadata) — but a OneDrive simple-PUT can report a full/expected size while
      // durably committing a TRUNCATED object, and item.size can be absent entirely.
      // So independently re-read the COMMITTED size from a fresh metadata GET and
      // compare to what we sent. This catches torn/partial commits for ALL content,
      // including non-sentinel JSON: ms_install_10's core collection.json shipped at
      // 31030/32402 bytes and slipped past the response-size check (no sentinel, so
      // the tail re-read below never fired). Cheap — a $select=size metadata GET, no
      // content download. Reads are best-effort (transient errors ride the backoff;
      // a read we genuinely cannot complete returns null = "cannot confirm", never a
      // false failure). On a confirmed mismatch, re-write once (the observed
      // torn-write was transient) then fail loud.
      //
      // 2.9.0 (part E §3.5, §4.2): the check first reads the head's cTag with the size. A
      // head that isn't our upload is settled from the versions list, never by rewriting
      // over someone else's save.
      const headMeta = async () => {
        for (let i = 0; ; i++) {
          try {
            const m = await this._metaTags(addr, 'id,cTag,eTag,size,lastModifiedDateTime');
            return m && typeof m === 'object' ? m : null;
          } catch (e) {
            if (i >= READ_RETRY_BACKOFF_MS.length) return null;
            await aifsSleep(READ_RETRY_BACKOFF_MS[i]);
          }
        }
      };
      // { head } when the head is (still, or after drift) ours; { done: true } when a later
      // write superseded our complete upload (success with superseded_by).
      const checkHead = async () => {
        const head = await headMeta();
        if (!head) return { head: null }; // can't confirm: never a false failure
        if (head.cTag && ours?.cTag && head.cTag !== ours.cTag) {
          const v = await this._supersededCheck({ base, ours, payloadLength: payload.length, sentinelKind });
          if (v === 'superseded') { supersededBy = head.cTag; return { done: true }; }
          if (v === 'torn') throw supersededError(head.cTag, 'torn_then_superseded');
          if (v === 'unverifiable') throw supersededError(head.cTag, 'unverifiable');
          // drift (no newer version; e.g. SharePoint post-processing): the head is the new baseline.
          ours = { ...ours, cTag: head.cTag, eTag: head.eTag || ours.eTag };
        }
        return { head };
      };
      // A rewrite over this call's own last upload only (E3): If-Match with its tag; on 412,
      // the same cTag means eTag drift (retry once with the new eTag), another cTag means
      // our torn upload was superseded.
      const rewrite = async () => {
        const prev = ours;
        let retried = false;
        for (;;) {
          try {
            item = await upload(ours?.eTag || null, { rewrite: true });
            break;
          } catch (err) {
            if (err instanceof AifsError) throw err;
            const status = err.status || err.response?.status;
            if (status !== 412) throw err;
            let now = null;
            try { now = await this._metaTags(addr); } catch { now = null; }
            if (!retried && now?.cTag && now.cTag === ours?.cTag && now.eTag) {
              ours = { ...ours, eTag: now.eTag };
              retried = true;
              continue;
            }
            throw supersededError(now?.cTag ?? null, 'torn_then_superseded');
          }
        }
        await adopt(item);
        if (guarded && large) {
          if ((await this._afterCommitCheck({ path, addr, base, ifRevision, checked: prev, ours, content })) === 'unconfirmed') unconfirmed = true;
        }
      };

      let done = false;
      let c = await checkHead();
      done = !!c.done;
      if (!done && c.head && typeof c.head.size === 'number' && c.head.size !== payload.length) {
        await rewrite();
        c = await checkHead();
        done = !!c.done;
        if (!done && c.head && typeof c.head.size === 'number' && c.head.size !== payload.length) {
          throw new AifsError(
            'AIFS_WRITE_VERIFY_FAILED',
            `write: sent ${payload.length} bytes to "${path}" but the backend's committed copy is ${c.head.size} bytes ` +
            `(re-read from a fresh metadata GET after one retry) — the upload was truncated or partial; ` +
            `do not trust the remote copy, re-write from source.`,
            { path, expected_bytes: payload.length, actual_bytes: c.head.size, verify: 'durable-readback' }
          );
        }
      }

      if (!done && sentinelKind) {
        // 'done' (superseded), true (the end marker survived) or false.
        const verifyOnce = async () => {
          const h = await checkHead();
          if (h.done) return 'done';
          const vRes = await this._graph(addr.content, { rawResponse: true });
          const back = Buffer.from(await vRes.arrayBuffer()).toString('utf-8');
          return detectSentinel(back) === sentinelKind;
        };
        let v = await verifyOnce();
        if (v === false) {
          await rewrite();
          v = await verifyOnce();
          if (v === false) {
            throw new AifsError(
              'AIFS_WRITE_VERIFY_FAILED',
              `write: AIFS:FILE-END sentinel did not survive the upload of "${path}" (retried once). ` +
              `The remote copy is likely tail-truncated — do not trust it; re-write from the canonical source.`,
              { path, sentinel_kind: sentinelKind }
            );
          }
        }
      }

      if (ours?.id) {
        this.pathCache.set(this._normalizePath(path), {
          id: ours.id, type: 'file', etag: ours.eTag, ctag: ours.cTag,
        });
      }
      if (unconfirmed) {
        try {
          process.stderr.write(`aifs: warning: write to ${path} done, but the conflict check couldn't be confirmed (the item's version history couldn't be read or didn't identify the versions)\n`);
        } catch { /* a warning never fails a write */ }
      }
      return {
        revision: ours?.cTag || null,
        ...(unconfirmed ? { guard_check: 'unconfirmed' } : {}),
        ...(supersededBy ? { superseded_by: supersededBy } : {}),
      };
    } catch (err) {
      if (err instanceof AifsError) throw err;
      this._handleGraphError(err, path);
    }
  }

  /** The item's current tags (and any other fields named in select). Throws on failure. */
  async _metaTags(addr, select = 'cTag,eTag') {
    const r = await this._graph(`${addr.meta}?$select=${select}`);
    return r.json();
  }

  /** The item's current cTag, best effort (null when it can't be read). */
  async _currentCTag(addr) {
    try { return (await this._metaTags(addr))?.cTag ?? null; } catch { return null; }
  }

  /** The item's versions (Graph driveItemVersion: id, size, lastModifiedDateTime, lastModifiedBy). Throws on failure. */
  async _listVersions(base, itemId) {
    return this._graphCollect(`${base}/items/${itemId}/versions`);
  }

  /** The single version whose lastModifiedDateTime and size equal ref's, or null (none or several). */
  _findVersion(versions, ref) {
    if (!ref || !Array.isArray(versions)) return null;
    const t = versionTime(ref);
    const hits = versions.filter((v) => v && versionTime(v) === t && !Number.isNaN(t)
      && Number(v.size) === Number(ref.size));
    return hits.length === 1 ? hits[0] : null;
  }

  /**
   * True when the list's order can be trusted as Graph's newest-first order. Order is
   * decided by list position, because lastModifiedDateTime has one-second precision and
   * two saves in the same second tie (OneDrive review round 1, item 1). Time and version
   * id are the cross-checks: every version has a time and none is newer than the one
   * listed before it; where both ids are numeric ("3.0") they must fall down the list;
   * and two neighbours in the same second must be settled by numeric ids. Otherwise the
   * order is ambiguous and callers return 'unverifiable' / 'unconfirmed'.
   */
  _newestFirst(versions) {
    if (!Array.isArray(versions)) return false;
    for (let i = 0; i < versions.length; i++) {
      const t = versionTime(versions[i]);
      if (Number.isNaN(t)) return false;
      if (i === 0) continue;
      const tPrev = versionTime(versions[i - 1]);
      if (t > tPrev) return false;
      const n = versionNumber(versions[i]);
      const nPrev = versionNumber(versions[i - 1]);
      if (n !== null && nPrev !== null && !(n < nPrev)) return false;
      if (t === tPrev && (n === null || nPrev === null)) return false;
    }
    return true;
  }

  /**
   * The head moved after our upload (part E §3.5 OneDrive rule): find our version in the
   * versions list by lastModifiedDateTime + size. A version listed before ours (newer) ->
   * 'superseded' when ours is complete (size, and the end marker when this call's
   * content has one), else 'torn'; ours listed first -> 'drift'; versions unavailable,
   * their order ambiguous (see _newestFirst) or ours not identifiable -> 'unverifiable'.
   */
  async _supersededCheck({ base, ours, payloadLength, sentinelKind }) {
    if (!ours?.id) return 'unverifiable';
    let versions;
    try { versions = await this._listVersions(base, ours.id); } catch { return 'unverifiable'; }
    if (!this._newestFirst(versions)) return 'unverifiable';
    const mine = this._findVersion(versions, ours);
    if (!mine) return 'unverifiable';
    if (versions.indexOf(mine) === 0) return 'drift';
    if (Number(mine.size) !== payloadLength) return 'torn';
    if (sentinelKind) {
      try {
        const r = await this._graph(`${base}/items/${ours.id}/versions/${encodeURIComponent(mine.id)}/content`, { rawResponse: true });
        const back = Buffer.from(await r.arrayBuffer()).toString('utf-8');
        if (detectSentinel(back) !== sentinelKind) return 'torn';
      } catch {
        return 'unverifiable';
      }
    }
    return 'superseded';
  }

  /**
   * After an upload session of a guarded write commits (decision 44 option c; part E
   * §4.2 step 4): the version just before ours must be the one the write checked. If
   * another version slipped in between, the last of them is checked for completeness,
   * the head is re-checked to still be ours, and it is restored as the current version
   * (POST restoreVersion), then the list is read again. Always ends in a conflict when a
   * version slipped in: restored true / false / "uncertain", with part E §3.2's
   * our_write_current. Order is by list position (newest first), not time. Returns 'ok', or
   * 'unconfirmed' when the versions can't be read, are not in newest-first order, or don't
   * identify ours and the checked one (never a conflict then).
   */
  async _afterCommitCheck({ path, addr, base, ifRevision, checked, ours, content }) {
    if (!ours?.id || !checked) return 'unconfirmed';
    let versions;
    try { versions = await this._listVersions(base, ours.id); } catch { return 'unconfirmed'; }
    if (!this._newestFirst(versions)) return 'unconfirmed';
    const mine = this._findVersion(versions, ours);
    const chk = this._findVersion(versions, checked);
    if (!mine || !chk) return 'unconfirmed';
    const tMine = versionTime(mine);
    const iMine = versions.indexOf(mine);
    const iChk = versions.indexOf(chk);
    // The checked version must be listed after (older than) ours.
    if (!(iChk > iMine)) return 'unconfirmed';
    // Versions listed between ours and the checked one slipped in; oldest first.
    const foreign = versions.slice(iMine + 1, iChk).reverse();
    if (foreign.length === 0) return 'ok';

    const other = foreign[foreign.length - 1];
    const otherRevisions = foreign.map((v) => ({ id: v.id, author: versionAuthor(v), modified: v.lastModifiedDateTime ?? null }));
    const who = versionAuthor(other) || 'someone';
    const when = utcWhen(other.lastModifiedDateTime);
    const common = {
      other_revision: other.id,
      other_revisions: otherRevisions,
      our_revision: ours.cTag,
      other_modified: other.lastModifiedDateTime ?? null,
      other_author: versionAuthor(other),
    };
    // Not restored: read the head before setting our_write_current (true only when it is ours).
    const notRestored = async (reason, extra = {}) => {
      const headCTag = await this._currentCTag(addr);
      const current = headCTag && headCTag === ours.cTag ? true : null;
      return new RevisionConflictError(path, ifRevision, headCTag ?? ours.cTag, {
        stage: 'after_write', reason, restored: false, our_write_current: current, ...common, ...extra,
        message: NOT_RESTORED_MSG({ path, who, when, reason, other: other.id, current }),
      });
    };

    // 1. The version to put back must be complete (its size, and the end marker when ours has one).
    try {
      const r = await this._graph(`${base}/items/${ours.id}/versions/${encodeURIComponent(other.id)}/content`, { rawResponse: true });
      const bytes = Buffer.from(await r.arrayBuffer());
      const mark = detectSentinel(content);
      const sizeOk = typeof other.size !== 'number' || bytes.length === other.size;
      if (!sizeOk || (mark && detectSentinel(bytes.toString('utf-8')) !== mark)) throw await notRestored('other_incomplete');
    } catch (err) {
      if (err instanceof RevisionConflictError) throw err;
      throw await notRestored('restore_failed', { restore_error: err?.message || String(err) });
    }
    // 2. The head must still be ours (restoreVersion has no If-Match; this check is the guard).
    let headNow;
    try { headNow = await this._metaTags(addr); } catch { throw await notRestored('head_unreadable'); }
    if (!headNow?.cTag || headNow.cTag !== ours.cTag) throw await notRestored('changed_again');
    // 3. Put the other version back.
    try {
      await this._graph(`${base}/items/${ours.id}/versions/${encodeURIComponent(other.id)}/restoreVersion`, { method: 'POST' });
    } catch (err) {
      throw await notRestored('restore_failed', { restore_error: err?.message || String(err) });
    }
    // 4. Read the list again: the version before the restored one must be ours.
    let restored = true;
    let slipped = [];
    try {
      const after = await this._listVersions(base, ours.id);
      const ordered = this._newestFirst(after);
      const mineAfter = ordered ? this._findVersion(after, ours) : null;
      const iAfter = mineAfter ? after.indexOf(mineAfter) : -1;
      if (iAfter !== 1) {
        restored = 'uncertain';
        // By position when ours is found; otherwise (best effort) everything after the head
        // not older than ours, same second included.
        const between = iAfter > 1 ? after.slice(1, iAfter)
          : after.slice(1).filter((v) => !(versionTime(v) < tMine) && v !== mineAfter);
        slipped = between.map((v) => ({ id: v.id, author: versionAuthor(v), modified: v.lastModifiedDateTime ?? null }));
      }
    } catch { /* the restore landed; whether anything slipped in can't be told */ }
    const headCTag = await this._currentCTag(addr);
    if (restored === 'uncertain') {
      throw new RevisionConflictError(path, ifRevision, headCTag, {
        stage: 'after_write', restored: 'uncertain', our_write_current: false, ...common,
        overwritten_revisions: slipped,
        message: SLIPPED_MSG({ path, who, slipped: slipped.map((s) => s.id), ours: ours.cTag }),
      });
    }
    throw new RevisionConflictError(path, ifRevision, headCTag, {
      stage: 'after_write', restored: true, our_write_current: false, ...common,
      message: RESTORED_MSG(path),
    });
  }

  /**
   * writeBatch — upload many files in a SINGLE process (bug bulkuploadserial).
   * Parity with the gdrive adapter. OneDrive/Graph does not permit duplicate-
   * named siblings (so the gdrive duplicate-parent-folder race doesn't apply
   * here), but we still pre-ensure the unique parent set once via _ensureDir
   * and then write each file — one process, per-file integrity verify, best-
   * effort (a single file's failure doesn't abort the batch).
   */
  async writeBatch(entries, options = {}) {
    await this._ensureAuth();
    if (!Array.isArray(entries) || entries.length === 0) {
      throw new AifsError('INVALID_ARGS', 'writeBatch: entries must be a non-empty array of {path, content}', { count: Array.isArray(entries) ? entries.length : 0 });
    }
    const uniqueParents = [...new Set(entries.map(e => this._parentPath(e.path)))];
    for (const parent of uniqueParents) {
      await this._ensureDir(parent);
    }
    const results = [];
    for (const entry of entries) {
      try {
        const r = await this.write(entry.path, entry.content, { ...options, ...(entry.options || {}) });
        results.push({
          path: entry.path, success: true, revision: r?.revision ?? null,
          ...(r?.guard_check ? { guard_check: r.guard_check } : {}),
          ...(r?.superseded_by ? { superseded_by: r.superseded_by } : {}),
          ...(r?.duplicates ? { duplicates: r.duplicates } : {}),
        });
      } catch (err) {
        // 2.9.0 (part E §3.1): a failure entry carries the error's details (folder and
        // action of a refused create, the REVISION_CONFLICT fields), not only code and message.
        const details = err && err.details && typeof err.details === 'object'
          ? stripDebugFields(err.details, { verbose: this._trace?.enabled === true }) : {};
        results.push({
          path: entry.path, success: false,
          error: { code: err.code || 'AIFS_WRITE_FAILED', message: err.message, ...details },
        });
      }
    }
    const failed = results.filter(r => !r.success).length;
    return { total: results.length, succeeded: results.length - failed, failed, results };
  }

  /**
   * statBatch — metadata for many paths in a SINGLE process (bug bulkuploadserial).
   * Makes the publish-updates Step 0 diff feasible without N Node spawns.
   */
  async statBatch(paths) {
    await this._ensureAuth();
    if (!Array.isArray(paths) || paths.length === 0) {
      throw new AifsError('INVALID_ARGS', 'statBatch: paths must be a non-empty array', {});
    }
    const results = [];
    for (const p of paths) {
      try {
        const s = await this.stat(p);
        results.push({ path: p, exists: true, id: s.id, size: s.size, mimeType: s.is_dir ? 'folder' : null, revision: s.revision });
      } catch (err) {
        if (err instanceof FileNotFoundError || err.status === 404) { results.push({ path: p, exists: false }); continue; }
        results.push({ path: p, success: false, error: { code: err.code || 'AIFS_STAT_FAILED', message: err.message } });
      }
    }
    return { total: results.length, results };
  }

  async list(path, recursive = false) {
    await this._ensureAuth();
    await this._guardOwnDrive(path);
    const addr = this._addr(path);
    try {
      const entries = [];
      let url = addr.child;
      do {
        const res = await this._graph(url);
        const data = await res.json();
        for (const item of data.value || []) {
          const isDir = !!item.folder;
          const entry = { name: item.name, type: isDir ? 'directory' : 'file' };
          if (!isDir) { entry.size = item.size || 0; entry.modified = item.lastModifiedDateTime; }
          const np = this._normalizePath(path);
          const entryPath = np === '/' ? `/${item.name}` : `${np}/${item.name}`;
          this.pathCache.set(entryPath, { id: item.id, type: entry.type, etag: item.eTag, ctag: item.cTag });
          entries.push(entry);
          if (recursive && isDir) {
            const sub = await this.list(entryPath, true);
            for (const s of sub) entries.push({ ...s, name: `${item.name}/${s.name}` });
          }
        }
        url = data['@odata.nextLink'] || null;
      } while (url);
      return entries;
    } catch (err) {
      if (err.status === 404) throw new PathNotFoundError(path);
      this._handleGraphError(err, path);
    }
  }

  async exists(path) {
    if (typeof path !== 'string' || !path) {
      throw new AifsError('INVALID_ARGS', 'exists: "path" must be a non-empty string', { path });
    }
    await this._ensureAuth();
    await this._guardOwnDrive(path);
    const addr = this._addr(path);
    try {
      const res = await this._graph(`${addr.meta}?$select=id,folder,eTag,cTag`, { allowNotFound: true });
      if (res.status === 404) {
        this.pathCache.delete(this._normalizePath(path));
        return { exists: false };
      }
      const data = await res.json();
      const isDir = !!data.folder;
      this.pathCache.set(this._normalizePath(path), {
        id: data.id, type: isDir ? 'directory' : 'file', etag: data.eTag, ctag: data.cTag,
      });
      return { exists: true, type: isDir ? 'directory' : 'file' };
    } catch (err) {
      if (err.status === 404) return { exists: false };
      this._handleGraphError(err, path);
    }
  }

  async stat(path) {
    await this._ensureAuth();
    await this._guardOwnDrive(path);
    const addr = this._addr(path);
    try {
      const res = await this._graph(
        `${addr.meta}?$select=id,size,lastModifiedDateTime,createdDateTime,cTag,eTag,folder,file,parentReference,webUrl`
      );
      const data = await res.json();
      return {
        id: data.id,
        // The item's home drive ID. Pointer-writers capture this so the discovery
        // pointer can carry a fully-qualified cross-drive reference (id:{drive_id}:{id}),
        // letting another member open content shared from this drive (C.1.3 crossdriveread).
        drive_id: data.parentReference?.driveId || null,
        // Browser-openable URL for the item (Graph webUrl). Lets invite-member put a real
        // clickable link to the bootstrap zip in the welcome email instead of a bare aifs
        // path (C.1.3.3 bootstraplinkunavailable). May be absent for some item types.
        web_url: data.webUrl || null,
        size: data.size || 0,
        modified: data.lastModifiedDateTime,
        created: data.createdDateTime,
        revision: data.cTag || null,
        is_dir: !!data.folder,
      };
    } catch (err) {
      if (err.status === 404) throw new FileNotFoundError(path);
      this._handleGraphError(err, path);
    }
  }

  async delete(path) {
    if (typeof path !== 'string' || !path) {
      throw new AifsError('INVALID_ARGS', 'delete: "path" must be a non-empty string', { path });
    }
    await this._ensureAuth();
    await this._guardOwnDrive(path);
    const itemId = await this._resolveItemId(path);
    if (!itemId) throw new FileNotFoundError(path);

    // Non-recursive contract (O2): refuse a non-empty directory even though
    // Graph DELETE is server-side recursive — keeps behavior identical across
    // backends. Hard-delete workflows must remove contents first.
    const cached = this.pathCache.get(this._normalizePath(path));
    if (cached && cached.type === 'directory') {
      const children = await this.list(path, false);
      if (children.length > 0) throw new NotEmptyError(path);
    }

    try {
      await this._graph(`${this._driveBaseFor(path)}/items/${itemId}`, { method: 'DELETE' });
      this.pathCache.delete(this._normalizePath(path));
    } catch (err) {
      if (err.status === 404) throw new FileNotFoundError(path);
      this._handleGraphError(err, path);
    }
  }

  async copy(source, destination) {
    if (typeof source !== 'string' || !source) {
      throw new AifsError('INVALID_ARGS', 'copy: "source" must be a non-empty string', { source });
    }
    if (typeof destination !== 'string' || !destination) {
      throw new AifsError('INVALID_ARGS', 'copy: "destination" must be a non-empty string', { destination });
    }
    await this._ensureAuth();
    await this._guardOwnDrive(source);

    const sourceId = await this._resolveItemId(source);
    if (!sourceId) throw new FileNotFoundError(source);

    const destParent = this._parentPath(destination);
    const destName = this._fileName(destination);
    await this._ensureDir(destParent);
    const parentMeta = await this._statRaw(destParent);
    if (!parentMeta) throw new PathNotFoundError(destParent);

    try {
      // Graph copy is async: 202 + Location monitor URL. Poll to completion so
      // the synchronous AIFS contract holds.
      const res = await this._graph(`${this._driveBaseFor(source)}/items/${sourceId}/copy`, {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({
          parentReference: { driveId: parentMeta.parentReference?.driveId, id: parentMeta.id },
          name: destName,
        }),
        rawResponse: true,
      });
      const monitor = res.headers.get('location');
      if (res.status === 202 && monitor) {
        await this._pollCopy(monitor, destination);
      }
    } catch (err) {
      this._handleGraphError(err, source);
    }
  }

  async _pollCopy(monitorUrl, destination) {
    const deadline = Date.now() + 60_000;
    let delay = 500;
    for (;;) {
      const res = await fetch(monitorUrl); // monitor URL is pre-authenticated
      const data = await res.json().catch(() => ({}));
      const status = data.status;
      if (status === 'completed' || res.status === 200 || res.status === 303) {
        this.pathCache.delete(this._normalizePath(destination));
        return;
      }
      if (status === 'failed') {
        throw new BackendError(`copy failed: ${data.error?.message || 'backend reported failure'}`);
      }
      if (Date.now() > deadline) {
        throw new BackendError(`copy did not complete within 60s (monitor: ${monitorUrl})`);
      }
      await aifsSleep(delay);
      delay = Math.min(delay * 1.5, 4000);
    }
  }

  // ─── ACL ops (Release B, contract 2.0) ───────────────────────────────
  //
  // Sharing is ADDITIVE ONLY. OneDrive/SharePoint inheritance is never
  // broken: `inherit:false` is deprecated (decision 2026-06-15-deprecate-
  // inherit-false) — if a caller passes it, we ignore it (grant additively)
  // and emit a one-line deprecation notice to stderr. The real limited-
  // visibility pattern is structural inheritance + owned content in the
  // member's own space, which works identically on gdrive and onedrive.
  //
  // Privileged ops (share/unshare/transferOwnership) are only ever invoked
  // through the permission-change-helper (user-clicked Accept, member token);
  // the adapter just implements the Graph call. getPermissions is read-only
  // and directly agent-callable (the verified-outcome gate).

  /** AIFS role → Graph permission roles (additive grant). commenter→read (OneDrive has no commenter). */
  _aifsRoleToGraphRoles(aifsRole) {
    const map = { reader: ['read'], commenter: ['read'], writer: ['write'] };
    if (!Object.prototype.hasOwnProperty.call(map, aifsRole)) {
      throw new InvalidRoleError(aifsRole);
    }
    return map[aifsRole];
  }

  /** Graph permission roles[] → AIFS role. write/owner/full-control → writer; else reader. */
  _graphRolesToAifs(roles) {
    const r = (roles || []).map((x) => String(x).toLowerCase());
    if (r.some((x) => x === 'write' || x === 'owner' || x.includes('full control') || x.startsWith('sp.full'))) {
      return 'writer';
    }
    return 'reader';
  }

  /** Best-effort subject string for a Graph permission object. */
  _permSubject(p) {
    const g = p.grantedToV2 || {};
    const u = g.user || g.siteUser;
    if (u) return u.email || u.loginName || u.displayName || u.id || 'unknown';
    if (g.group) return g.group.email || g.group.displayName || g.group.id || 'group';
    if (g.siteGroup) return g.siteGroup.loginName || g.siteGroup.displayName || g.siteGroup.id || 'group';
    if (Array.isArray(p.grantedToIdentitiesV2) && p.grantedToIdentitiesV2.length) {
      const ids = p.grantedToIdentitiesV2
        .map((i) => i?.user?.email || i?.user?.loginName || i?.user?.displayName)
        .filter(Boolean);
      if (ids.length) return ids.join(', ');
    }
    if (p.grantedTo?.user) return p.grantedTo.user.email || p.grantedTo.user.displayName || 'unknown';
    if (p.link) return `link:${p.link.scope || 'unknown'}`;
    return 'unknown';
  }

  /** Does a Graph permission object grant access to the given subject (email/loginName/objectId)? */
  _permMatchesSubject(p, subjLower) {
    const cands = [];
    const g = p.grantedToV2 || {};
    for (const k of ['user', 'siteUser', 'group', 'siteGroup']) {
      const o = g[k];
      if (o) cands.push(o.email, o.loginName, o.displayName, o.id);
    }
    if (Array.isArray(p.grantedToIdentitiesV2)) {
      for (const i of p.grantedToIdentitiesV2) {
        const o = i?.user || {};
        cands.push(o.email, o.loginName, o.displayName, o.id);
      }
    }
    if (p.grantedTo?.user) cands.push(p.grantedTo.user.email, p.grantedTo.user.displayName, p.grantedTo.user.id);
    return cands.filter(Boolean).some((c) => String(c).toLowerCase() === subjLower);
  }

  /** Reverse-lookup a Graph item id to a known AIFS path via the path cache; null if unknown. */
  _idToPath(itemId) {
    if (!itemId) return null;
    for (const [path, entry] of this.pathCache) {
      if (entry?.id === itemId) return path;
    }
    return null;
  }

  /**
   * Turn a Graph `inheritedFrom` itemReference into an AIFS reference (finding 73):
   * known cached path → logical path from `path` (".../root:/a/b", same drive) →
   * drive-qualified anchor `id:{driveId}:{id}` → `onedrive-id:{id}` → null.
   */
  _inheritedFromRef(ref) {
    if (!ref || typeof ref !== 'object') return null;
    const { id, driveId } = ref;
    const known = this._idToPath(id);
    if (known) return known;
    const configuredDrive = this.connection?.drive_id || null;
    const sameDrive = !driveId || !configuredDrive || driveId === configuredDrive;
    if (typeof ref.path === 'string' && sameDrive) {
      const i = ref.path.indexOf('root:');
      if (i !== -1) {
        const rel = decodeURIComponent(ref.path.slice(i + 5));
        return this._normalizePath(rel || '/');
      }
    }
    if (id && driveId) return `id:${driveId}:${id}`;
    if (id) return `onedrive-id:${id}`;
    return null;
  }

  /** Page through a Graph collection, returning all `value` entries. */
  async _graphCollect(firstUrl) {
    const out = [];
    let url = firstUrl;
    while (url) {
      const res = await this._graph(url);
      const data = await res.json();
      out.push(...(data.value || []));
      url = data['@odata.nextLink'] || null;
    }
    return out;
  }

  /**
   * Grant `subject` the `role` at `path` (additive). subject = a member email
   * or an M365 group (email or objectId). Returns { shared, permission_id, path }.
   */
  async share(path, subject, role, options = {}) {
    await this._ensureAuth();
    if (!subject || typeof subject !== 'string') {
      throw new InvalidSubjectError(subject, 'must be an email or group address/objectId');
    }
    const graphRoles = this._aifsRoleToGraphRoles(role);
    if (options.inherit === false) {
      // O5 / decision 2026-06-15-deprecate-inherit-false: never break inheritance.
      process.stderr.write(
        '[aifs] note: inherit:false is deprecated and ignored on onedrive — grant applied additively (parent inheritance unchanged).\n'
      );
    }
    const isEmail = subject.includes('@');
    if (isEmail && !EMAIL_RE.test(subject.trim())) {
      throw new InvalidSubjectError(subject, 'malformed email address');
    }
    const itemId = await this._resolveItemId(path);
    if (!itemId) throw new PathNotFoundError(path);
    const base = this._driveBaseFor(path);
    const recipient = isEmail ? { email: subject.trim() } : { objectId: subject };
    // Finding 72: a recipient outside the tenant has no account to grant directly —
    // Graph must send the sharing invitation so the guest can redeem it. Tenant users
    // keep the silent grant (agent-index sends its own onboarding mail).
    const external = isEmail ? await this._isExternalRecipient(subject.trim()) : false;
    let res;
    try {
      res = await this._graph(`${base}/items/${itemId}/invite`, {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({
          recipients: [recipient],
          roles: graphRoles,
          requireSignIn: true,
          sendInvitation: external,
        }),
      });
    } catch (err) {
      this._handlePermissionError(err, path, subject, role, { external });
    }
    const data = await res.json().catch(() => ({}));
    const permission_id = data?.value?.[0]?.id ?? null;
    return { shared: true, permission_id, path, inherit_disabled: false, external, invitation_sent: external };
  }

  /** Verified domains of the signed-in tenant (lower-case), or null if unreadable. Cached. */
  async _tenantVerifiedDomains() {
    if (this._tenantDomains !== undefined) return this._tenantDomains;
    try {
      const res = await this._graph('/organization?$select=verifiedDomains');
      const data = await res.json();
      const names = (data?.value || [])
        .flatMap((o) => o?.verifiedDomains || [])
        .map((d) => String(d?.name || '').toLowerCase())
        .filter(Boolean);
      this._tenantDomains = names.length ? names : null;
    } catch {
      this._tenantDomains = null;
    }
    return this._tenantDomains;
  }

  /**
   * Is this email outside the tenant? Domain check against the tenant's verified
   * domains first; if those can't be read, ask resolveIdentity — a genuine
   * "no matching user" means external. Any other resolver failure (e.g. missing
   * User.Read.All) is treated as internal, i.e. the pre-4.0.1 behaviour.
   */
  async _isExternalRecipient(email) {
    const domain = String(email).split('@').pop().toLowerCase();
    const domains = await this._tenantVerifiedDomains();
    if (domains) return !domains.includes(domain);
    try {
      await this.resolveIdentity(email);
      return false;
    } catch (e) {
      return e?.code === 'INVALID_SUBJECT';
    }
  }

  /**
   * Revoke `subject`'s explicit grant at `path`. Mirrors gdrive: list → match →
   * DELETE by permission id. Returns { unshared: true } if a grant was removed,
   * { unshared: false } if the subject had no explicit permission here (soft).
   */
  async unshare(path, subject) {
    await this._ensureAuth();
    if (!subject || typeof subject !== 'string') {
      throw new InvalidSubjectError(subject, 'must be an email or group address/objectId');
    }
    const itemId = await this._resolveItemId(path);
    if (!itemId) throw new PathNotFoundError(path);
    const base = this._driveBaseFor(path);
    let perms;
    try {
      perms = await this._graphCollect(`${base}/items/${itemId}/permissions`);
    } catch (err) {
      this._handlePermissionError(err, path, subject, null);
    }
    const subjLower = subject.toLowerCase();
    const match = perms.find((p) => this._permMatchesSubject(p, subjLower));
    if (!match) return { unshared: false, path };
    try {
      await this._graph(`${base}/items/${itemId}/permissions/${match.id}`, { method: 'DELETE' });
    } catch (err) {
      this._handlePermissionError(err, path, subject, null);
    }
    return { unshared: true, path };
  }

  /**
   * List permissions at `path`. options.includeInherited (default true) controls
   * whether inherited grants are returned. Read-only; agent-callable.
   */
  async getPermissions(path, options = {}) {
    await this._ensureAuth();
    const includeInherited = options.includeInherited !== false;
    const itemId = await this._resolveItemId(path);
    if (!itemId) throw new PathNotFoundError(path);
    const base = this._driveBaseFor(path);
    // Listing version 2 (part E §4.5, §6): the item's drive and containing folder, best effort.
    let driveId = null;
    let parent = null;
    try {
      const mRes = await this._graph(`${base}/items/${itemId}?$select=id,root,parentReference`);
      const m = await mRes.json();
      const pr = m?.parentReference || {};
      driveId = pr.driveId ?? null;
      parent = (!m?.root && pr.id) ? { id: pr.id, drive_id: pr.driveId ?? null } : null;
    } catch { /* drive and parent unknown: null */ }
    const shape = { path, itemId, driveId, parent, callerCanEdit: null };
    let perms;
    try {
      perms = await this._graphCollect(`${base}/items/${itemId}/permissions`);
    } catch (err) {
      const status = err?.status || err?.response?.status;
      if (!(err instanceof AifsError) && status === 403) {
        // A refused listing is "can't see", not ACCESS_DENIED (E5); a 403 for throttling or
        // quota is BACKEND_ERROR with its reason, never visible: false (part E §2.1).
        if (classify403(err) === 'permission') return listingHidden({ ...shape, reason: 'backend_refused' });
        const reason = errorReason(err) || classify403(err);
        throw new BackendError(`Microsoft Graph refused the permission listing of ${path} (${reason})`, err, { reason, path });
      }
      this._handlePermissionError(err, path, null, null);
    }
    const entries = perms.map((p) => this._permEntry(p));
    // Visibility is decided on the unfiltered entries; include_inherited:false filters afterwards.
    // partial_permissions is always the unfiltered entries, as on gdrive (review round 2, item 4).
    const returned = includeInherited ? entries : entries.filter((e) => e.inherited !== true);
    if (!hasOwnerOrEditor(entries)) {
      return listingHidden({ ...shape, reason: entries.length ? 'incomplete_listing' : 'not_editor', partialEntries: entries });
    }
    return listingVisible({ ...shape, entries: returned });
  }

  /** One version-2 permission entry for a Graph permission (part E §4.5 step 2). */
  _permEntry(p) {
    const inherited = !!p.inheritedFrom;
    const roles = Array.isArray(p.roles) ? p.roles.map(String) : [];
    return {
      subject: this._permSubject(p),
      subject_type: this._permSubjectType(p),
      role: this._graphRolesToAifs(p.roles),
      backend_role: roles.join(','),
      backend_role_name: roles.map((r) => GRAPH_ROLE_NAMES[r.toLowerCase()] || r).join(', '),
      permission_id: p.id || null,
      // Graph often omits inheritedFrom (finding 73; e.g. access through site membership):
      // absence doesn't prove a direct grant, so inherited is null, not false.
      inherited: inherited ? true : null,
      // Finding 73: populated from Graph's `inheritedFrom` itemReference when Graph reports it.
      inherited_from: inherited ? this._inheritedFromRef(p.inheritedFrom) : null,
      inherited_from_id: p.inheritedFrom?.id ?? null,
      inherited_from_drive_id: p.inheritedFrom?.driveId ?? null,
      inherited_via: inherited ? 'folder' : null,
      granted_date: null, // Graph permission resource has no creation time
    };
  }

  /** user | group | site_group | link | anyone | unknown, for a Graph permission. */
  _permSubjectType(p) {
    const g = p.grantedToV2 || {};
    if (g.user || g.siteUser) return 'user';
    if (g.group) return 'group';
    if (g.siteGroup) return 'site_group';
    if (p.grantedTo?.user) return 'user';
    if (p.link) return p.link.scope === 'anonymous' ? 'anyone' : 'link';
    if (Array.isArray(p.grantedToIdentitiesV2) && p.grantedToIdentitiesV2.length) return 'user';
    return 'unknown';
  }

  /**
   * Permission-aware enumeration under a scope. Portable subset: scope (absolute
   * path), type (folder|file|any), nameContains, maxResults. Mirrors gdrive's
   * contract (returns { results, truncated }). Graph returns only items the
   * caller can access, so permission-awareness is automatic.
   *
   * With nameContains: Graph drive `search(q=...)` (recursive under scope).
   * Without: a children listing of the scope (one level) — sufficient for the
   * path→id and policy-probe usages and permission-aware. Not byte-for-byte
   * identical to gdrive's recursive type-only search; documented as such.
   */
  async search(query) {
    await this._ensureAuth();
    const scope = query?.scope;
    if (!scope || typeof scope !== 'string' || !(scope.startsWith('/') || this._isAnchor(scope))) {
      throw new InvalidScopeError(scope, 'must be an absolute path or id: anchor');
    }
    const type = query.type || 'any';
    if (!['folder', 'file', 'any'].includes(type)) {
      throw new InvalidScopeError(scope, `invalid type "${type}"`);
    }
    const nameContains = query.nameContains || query.name_contains || null;
    const maxResults = Math.min(query.maxResults || query.max_results || 100, 1000);

    await this._resolveAnchorDrive(scope); // finding 63 — before computing the base
    const base = this._driveBaseFor(scope);
    const norm = this._normalizePath(scope);
    const isRoot = !this._isAnchor(scope) && norm === '/';
    let scopeId = null;
    if (!isRoot) {
      scopeId = await this._resolveItemId(scope);
      if (!scopeId) throw new InvalidScopeError(scope, 'scope path does not exist or is not visible');
    }

    const select = '$select=id,name,folder,file,parentReference,lastModifiedDateTime,createdBy';
    let firstUrl;
    if (nameContains) {
      const q = encodeURIComponent(String(nameContains));
      const stem = isRoot ? `${base}/root` : `${base}/items/${scopeId}`;
      firstUrl = `${stem}/search(q='${q}')?${select}&$top=${maxResults}`;
    } else {
      const stem = isRoot ? `${base}/root` : `${base}/items/${scopeId}`;
      firstUrl = `${stem}/children?${select}&$top=${maxResults}`;
    }

    let items, truncated = false;
    try {
      let url = firstUrl;
      items = [];
      const res = await this._graph(url);
      const data = await res.json();
      items.push(...(data.value || []));
      truncated = !!data['@odata.nextLink'] && items.length >= maxResults;
    } catch (err) {
      this._handleGraphError(err, scope);
    }

    const ncLower = nameContains ? String(nameContains).toLowerCase() : null;
    const results = [];
    // B15 (CI-025): Graph search results usually carry parentReference.id but not
    // parentReference.path, so a nested hit's folder is found by walking up from its
    // parent id to the scope (one lookup per distinct folder, cached for this call).
    const scopePath = isRoot ? '' : norm.replace(/\/$/, '');
    const folderPath = new Map();
    if (scopeId) folderPath.set(scopeId, scopePath);
    const pathOfFolder = async (id, depth = 0) => {
      if (!id) return null;
      if (folderPath.has(id)) return folderPath.get(id);
      if (depth > 32) return null;
      let out = null;
      try {
        const res = await this._graph(`${base}/items/${id}?$select=id,name,root,parentReference`);
        const d = await res.json();
        if (d.root) out = isRoot ? '' : null; // the drive root, above a non-root scope
        else {
          const up = await pathOfFolder(d.parentReference?.id, depth + 1);
          out = up === null ? null : `${up}/${d.name}`;
        }
      } catch { out = null; }
      folderPath.set(id, out);
      return out;
    };
    for (const f of items) {
      const isFolder = !!f.folder;
      if (type === 'folder' && !isFolder) continue;
      if (type === 'file' && isFolder) continue;
      if (ncLower && !(f.name || '').toLowerCase().includes(ncLower)) continue;
      let p = this._idToPath(f.id);
      if (!p) {
        const baseScope = isRoot ? '' : norm.replace(/\/$/, '');
        // CI-025: a name search is recursive, so a hit may sit below the scope.
        // For a plain scope, use the item's parent path (parentReference.path,
        // "/drive/root:/a/b" or "/drives/{id}/root:/a/b") when Graph returns it.
        const parentPath = typeof f.parentReference?.path === 'string'
          ? (() => { try { return decodeURIComponent(f.parentReference.path.replace(/^.*?root:/, '')); } catch { return null; } })()
          : null;
        if (!this._isAnchor(scope) && parentPath !== null && (parentPath === '' || parentPath.startsWith('/'))) {
          p = `${parentPath.replace(/\/$/, '')}/${f.name}`;
        } else if (nameContains && f.parentReference?.id) {
          const up = await pathOfFolder(f.parentReference.id);
          p = up === null ? null : `${up}/${f.name}`;
        } else {
          p = this._isAnchor(scope) ? `${norm}/${f.name}` : `${baseScope}/${f.name}`;
        }
      }
      if (p === null) continue; // its folder couldn't be placed under the scope: never report a wrong path
      results.push({
        path: p,
        id: f.id,
        type: isFolder ? 'folder' : 'file',
        name: f.name,
        owner: f.createdBy?.user?.email || f.createdBy?.user?.displayName || null,
        modified: f.lastModifiedDateTime || null,
      });
      if (results.length >= maxResults) break;
    }
    return { results, truncated };
  }

  /**
   * Not supported on OneDrive/SharePoint: items are owned by the user or the
   * site, and Microsoft Graph has no per-item ownership-transfer analog to
   * Drive's. Member departure is handled via the standards' `owner_departed`
   * pointer annotation + M365 admin retention/site action — not a live transfer.
   */
  async transferOwnership() {
    throw new NotImplementedError(
      'transferOwnership',
      'OneDrive/SharePoint (items are owned by the user or site; no per-item transfer in Graph — handle member departure via owner_departed + M365 admin retention)'
    );
  }

  /** Map Graph permissions-API errors to typed AIFS errors (richer than file-op mapping). */
  _handlePermissionError(err, path, subject, role, ctx = {}) {
    if (err instanceof AifsError) throw err;
    const status = err.status || err.response?.status;
    const gErr = err?.body?.error || {};
    const message = gErr.message || err?.message || '';
    const codes = [gErr.code, gErr.innerError?.code, gErr.innererror?.code].filter(Boolean).join('/');
    const graphDetail = `Graph ${status ?? 'unknown'}${codes ? ` ${codes}` : ''}: ${message}`;
    // Finding 72: a recipient outside the tenant is refused by the tenant/site
    // external-sharing policy. That is NOT an invalid identity — never report a
    // syntactically valid external email as "not a valid identity".
    const policyWording = /shar(e|ing)[^.]*(disabled|not allowed|blocked|restricted|turned off)|external (user|sharing|recipient)|outside (of )?(your|the) organi[sz]ation|guest|notAllowed|ExternalSharing/i;
    if (ctx.external) {
      // A bare 403/accessDenied can also mean the caller lacks share rights on the
      // item — that stays ACCESS_DENIED below unless Graph names a sharing policy.
      if (/notAllowed|sharingFailed/i.test(codes) ||
          policyWording.test(message) || /sharingFailed|problem sharing/i.test(message)) {
        // Finding 84: a generic sharingFailed / "problem sharing" with no policy
        // wording (and no notAllowed code) is only *probably* the policy.
        const policyInferred = !policyWording.test(message) && !/notAllowed/i.test(codes);
        throw new ExternalShareBlockedError(subject, path, { status: status ?? null, code: codes || null, message }, { policyInferred });
      }
    } else if (policyWording.test(message) && /outside|external|guest/i.test(message)) {
      throw new ExternalShareBlockedError(subject, path, { status: status ?? null, code: codes || null, message });
    }
    // identitymap diagnosability: Graph returns a generic "sharingFailed / please
    // try again later" when a TENANT recipient doesn't resolve — it LOOKS transient
    // but isn't. Classify it as an unresolvable subject so the caller stops retrying
    // and fixes the identity (bug 20260617-8d20ea22-identitymap). Only for tenant
    // recipients (external ones are handled above).
    if (!ctx.external && /does not exist|invalid.*recipient|invalid.*principal|could not be found|unknown.*user|sharingFailed|problem sharing/i.test(`${codes} ${message}`)) {
      throw new InvalidSubjectError(
        subject,
        `could not be resolved to a grantable identity in this tenant — resolve the recipient (aifs_resolve_identity) and grant the resolved UPN/objectId, not the roster email (${graphDetail})`
      );
    }
    switch (status) {
      case 401: throw rejectedSignInError(null);
      case 403: {
        const kind = classify403(err);
        if (kind === 'permission') throw new AccessDeniedError(path, role ? 'share' : 'access permissions on', graphDetail);
        const reason = gErr.code || kind;
        throw new BackendError(`Microsoft Graph permissions error (${graphDetail})`, err, { reason, path });
      }
      case 404: throw new PathNotFoundError(path);
      default:
        throw new BackendError(`Microsoft Graph permissions error (${graphDetail})`, err);
    }
  }

  /**
   * Resolve a member reference (email / UPN / objectId) to the tenant's
   * grantable identity. Returns { id, upn, mail } — `id` (objectId) is the most
   * robust recipient for a Graph invite. Throws InvalidSubjectError if no user
   * matches. This is the onedrive answer to identitymap: the roster email is
   * often NOT the grantable identity, and the resolution is per-user (UPN for
   * one member, a proxy/vanity for another), so we look it up rather than guess.
   * gdrive's analog is a no-op passthrough (the email IS the grantable identity).
   * Callers (invite-member) resolve ONCE at invite and persist the result as the
   * member's `sharing_identity`; share-spec composition then uses that.
   */
  async resolveIdentity(ref) {
    await this._ensureAuth();
    if (!ref || typeof ref !== 'string') throw new InvalidSubjectError(ref, 'empty reference');
    const r = String(ref).replace(/^mailto:/i, '').trim();
    const pick = (u) => ({ id: u.id, upn: u.userPrincipalName || null, mail: u.mail || null });
    // A 403 / Authorization_RequestDenied here does NOT mean "no such user" — it
    // means the app registration can't READ THE DIRECTORY (missing User.Read.All).
    // Swallowing it as a fall-through and then throwing INVALID_SUBJECT is the
    // errormask half of bug 20260620-8d20ea22-identityperm: it sent a real install
    // hunting for an account that demonstrably existed. Detect it and surface a
    // distinct, actionable ACCESS_DENIED instead; only a genuine 404/empty result
    // is an unresolvable subject.
    const isPermissionDenied = (e) =>
      e?.status === 403 ||
      /Authorization_RequestDenied|Insufficient privileges|insufficient.*scope/i.test(e?.body?.error?.message || e?.message || '');
    let denied = false;
    // 1) Direct GET — ref is already a UPN or objectId.
    try {
      const res = await this._graph(`/users/${encodeURIComponent(r)}?$select=id,userPrincipalName,mail`, { allowNotFound: true });
      if (res.status !== 404) { const u = await res.json(); if (u?.id) return pick(u); }
    } catch (e) { if (isPermissionDenied(e)) denied = true; /* else fall through to filter */ }
    // 2) Filter on mail / UPN / proxyAddresses (proxy covers vanity addresses
    //    like bill@agent-index.ai -> BillSalak@...onmicrosoft.com). proxyAddresses
    //    filtering needs the advanced-query header.
    const esc = r.replace(/'/g, "''");
    const filt = `mail eq '${esc}' or userPrincipalName eq '${esc}' or proxyAddresses/any(p:p eq 'SMTP:${esc}') or proxyAddresses/any(p:p eq 'smtp:${esc}')`;
    try {
      const res = await this._graph(
        `/users?$select=id,userPrincipalName,mail&$count=true&$filter=${encodeURIComponent(filt)}`,
        { headers: { ConsistencyLevel: 'eventual' }, allowNotFound: true }
      );
      if (res.status !== 404) { const data = await res.json(); const u = (data.value || [])[0]; if (u?.id) return pick(u); }
    } catch (e) { if (isPermissionDenied(e)) denied = true; /* else fall through to throw */ }
    if (denied) {
      throw new AccessDeniedError(
        r,
        'resolve the member identity — the Entra app registration is missing the delegated Microsoft Graph permission "User.Read.All". Add it to the app, grant admin consent, then re-authenticate (aifs_authenticate). The account most likely exists; this is a consent gap, not a missing user. Operation',
      );
    }
    throw new InvalidSubjectError(ref, 'no matching user found in the tenant (checked UPN, mail, and proxy addresses)');
  }

  // ─── Large upload (session) ──────────────────────────────────────────

  /**
   * Upload over 4 MB through an upload session. The session is created with If-Match when
   * given, but it commits with "replace" when the last chunk arrives, so (2.9.0, part E
   * §4.2) opts.beforeLastChunk, when given, runs just before the last chunk: if it throws,
   * the session is cancelled (DELETE uploadUrl) and nothing is committed.
   */
  async _uploadLarge(addr, payload, etagForIfMatch, opts = {}) {
    const headers = { 'Content-Type': 'application/json' };
    if (etagForIfMatch) headers['if-match'] = etagForIfMatch;
    const sessionRes = await this._graph(`${addr.content.replace(/\/content$/, '')}/createUploadSession`, {
      method: 'POST',
      headers,
      body: JSON.stringify({ item: { '@microsoft.graph.conflictBehavior': 'replace' } }),
    });
    const { uploadUrl } = await sessionRes.json();
    const total = payload.length;
    let start = 0;
    let lastItem = null;
    while (start < total) {
      const end = Math.min(start + UPLOAD_CHUNK_BYTES, total);
      const chunk = payload.subarray(start, end);
      if (end === total && typeof opts.beforeLastChunk === 'function') {
        try {
          await opts.beforeLastChunk();
        } catch (err) {
          try { await fetch(uploadUrl, { method: 'DELETE' }); } catch { /* the session expires on its own */ }
          throw err;
        }
      }
      const res = await fetch(uploadUrl, {
        method: 'PUT',
        headers: {
          'Content-Length': String(chunk.length),
          'Content-Range': `bytes ${start}-${end - 1}/${total}`,
        },
        body: chunk,
      });
      if (!res.ok && res.status !== 202) {
        const e = new Error(`upload session chunk failed: ${res.status} ${res.statusText}`);
        e.status = res.status;
        throw e;
      }
      if (res.status === 200 || res.status === 201) lastItem = await res.json().catch(() => null);
      start = end;
    }
    return lastItem || {};
  }

  // ─── Provisioning guard ──────────────────────────────────────────────

  /** True when the path targets the member's OWN OneDrive (a bare id-anchor, or a
   *  config with no site/drive so the default drive is /me/drive). A cross-drive
   *  anchor (id:{driveId}:{itemId}) targets ANOTHER member's drive, so it is not
   *  own-drive and must not be gated on the caller's own-drive provisioning. */
  _isOwnDrive(path) {
    if (this._isAnchor(path)) {
      const { driveId, id } = this._parseAnchor(path);
      if (driveId) return false;
      // A bare anchor already found on the configured site drive (finding 63) is not own-drive.
      const pinned = this._anchorBase.get(id);
      return !(pinned && pinned !== '/me/drive');
    }
    return (!this.connection.site_id && !this.connection.drive_id);
  }

  /** Configured (org) drive base, or null when the connection names no drive. */
  _configuredDriveBase() {
    return this.connection?.drive_id ? this._driveBase() : null;
  }

  /**
   * Finding 63: a bare `id:{itemId}` anchor resolves against /me/drive by design,
   * but org items addressed by bare id (org-config `id:{org_config_id}`, collection
   * dirs `id:{folder_id}`) live in the configured SharePoint site drive. Probe the
   * anchor item on /me/drive first; only if that is a 404/itemNotFound AND the
   * connection has a configured drive, retry ONCE on the configured drive and pin
   * the anchor there for this process. Never falls back the other way, and never
   * touches absolute paths or drive-qualified anchors. Idempotent; best-effort
   * (a non-404 probe error leaves the anchor on /me/drive, i.e. old behaviour).
   */
  async _resolveAnchorDrive(path) {
    if (!this._isAnchor(path)) return;
    const { driveId, id } = this._parseAnchor(path);
    if (driveId || !id || this._anchorBase.has(id)) return;
    // Drive-relative aliases (id:root, approot, special/...) always mean the caller's
    // OWN drive; never re-point them, or an unprovisioned member's private space
    // would be created in the org's site library (4.0.1 review).
    if (/^(root|approot|special)\b/i.test(id)) return;
    const configured = this._configuredDriveBase();
    if (!configured || configured === '/me/drive') return;
    const isNotFound = (e) =>
      e?.status === 404 || /itemNotFound/i.test(e?.body?.error?.code || '');
    let ownNotFound = false;
    try {
      const r = await this._graph(`/me/drive/items/${id}?$select=id`, { allowNotFound: true });
      ownNotFound = r.status === 404;
    } catch (e) {
      if (!isNotFound(e)) return; // auth/throttle/etc: leave unresolved, op reports it
      ownNotFound = true;
    }
    const trace = this._trace || NO_TRACE;
    if (!ownNotFound) {
      this._anchorBase.set(id, '/me/drive');
      if (trace.enabled) trace(`anchor ${id}: found in your OneDrive`);
      return;
    }
    try {
      const r2 = await this._graph(`${configured}/items/${id}?$select=id`, { allowNotFound: true });
      if (r2.status !== 404) {
        this._anchorBase.set(id, configured);
        if (trace.enabled) trace(`anchor ${id}: not in your OneDrive, pinned to the org library`);
      } else if (trace.enabled) {
        trace(`anchor ${id}: not in your OneDrive or the org library`);
      }
    } catch { /* not on the configured drive either — the op's own 404 stands */ }
  }

  /** Guard own-drive access: a member's OneDrive provisions lazily (first
   *  office.com sign-in). Surface a clear NOT_PROVISIONED instead of a
   *  misleading FILE_NOT_FOUND. Cached per process; configured SharePoint
   *  org-root paths skip it entirely. */
  async _guardOwnDrive(path) {
    await this._resolveAnchorDrive(path); // finding 63 — before deciding own-drive
    if (!this._isOwnDrive(path) || this._ownDriveOk) return;
    const r = await this._graph('/me/drive?$select=id', { allowNotFound: true });
    if (r.status === 404) {
      // memberlicense (bug 20260615-8d20ea22-memberlicense): a 404 here has two
      // distinct causes with different fixes — (a) no OneDrive license (admin
      // must assign one) vs (b) licensed but never signed in (member self-fixes
      // at office.com). Best-effort: inspect the error body to point at the
      // right remedy instead of always saying "sign in".
      let detail = '';
      try { const b = await r.json(); detail = `${b?.error?.code || ''} ${b?.error?.message || ''}`; } catch { /* */ }
      if (/licen[sc]|not provisioned for|no.*service plan|sharepoint.*licen|tenant.*sharepoint/i.test(detail)) {
        throw new NotProvisionedError(
          "Your account doesn't have a OneDrive license, so a personal space can't be created. Ask your Microsoft 365 admin to assign a license that includes OneDrive/SharePoint (it's included in Business Standard/Premium and E3). You can still use org shared collections via site membership."
        );
      }
      throw new NotProvisionedError(
        "Your OneDrive isn't set up yet. Sign in once at https://office.com (open OneDrive), then re-run setup. (If your admin says you have no OneDrive license, that's the cause instead — ask them to assign one.)"
      );
    }
    this._ownDriveOk = true;
  }

  /** Resolve a SharePoint site URL to { site_id, drive_id } (adapter-internal
   *  helper used by create-org; not a contract op). */
  async resolveSite(siteUrl) {
    await this._ensureAuth();
    let u;
    try { u = new URL(siteUrl); } catch { throw new AifsError('INVALID_ARGS', `resolveSite: invalid site URL "${siteUrl}"`, { siteUrl }); }
    const rel = u.pathname.replace(/\/+$/, '');
    if (!rel || rel === '/') {
      throw new AifsError('INVALID_ARGS', 'resolveSite: site URL must include a /sites/<name> path', { siteUrl });
    }
    try {
      // Colon form, NO $select (Graph 400s with it on the colon-addressed path).
      const site = await (await this._graph(`/sites/${u.hostname}:${rel}`)).json();
      const drive = await (await this._graph(`/sites/${site.id}/drive?$select=id,name`)).json();
      return { site_id: site.id, drive_id: drive.id, site_web_url: site.webUrl, drive_name: drive.name };
    } catch (err) {
      if (err instanceof AifsError) throw err;
      this._handleGraphError(err, siteUrl);
    }
  }

  // ─── Graph plumbing ──────────────────────────────────────────────────

  /**
   * One Microsoft Graph request. 2.9.0:
   *   - A 401 on a token that hasn't expired (a revoke or a password reset; continuous
   *     access evaluation) renews once and repeats the request (part A §4.4, A3). A
   *     rejected renewal throws the plain expired error; a busy or unreachable renewal
   *     throws its own (transient) error; a second 401 falls through to the 401 error,
   *     which _handleGraphError reports with the same plain message. noAuthRetry: true
   *     skips it (exchangeCode, which runs with the library holding the credential lock).
   *   - With AIFS_VERBOSE each request is traced: method, path and status, with timing
   *     (part E §4.6). Never the token or the body.
   */
  async _graph(urlOrPath, options = {}) {
    const { method = 'GET', headers = {}, body, allowNotFound = false, noAuthRetry = false } = options;
    const url = urlOrPath.startsWith('https://') ? urlOrPath : `${GRAPH_ROOT}${urlOrPath}`;
    const trace = this._trace || NO_TRACE;
    const label = trace.enabled ? `graph ${method} ${this._traceUrl(url)}` : '';
    const doFetch = () => {
      const run = () => fetch(url, {
        method,
        headers: { Authorization: `Bearer ${this.tokens.access_token}`, ...headers },
        body: body !== undefined ? body : undefined,
      });
      if (!trace.enabled) return run();
      return trace.timed(label, async () => {
        const r = await run();
        trace.note(`-> ${r.status}`);
        return r;
      });
    };
    let res = await doFetch();
    if (res.status === 401 && !noAuthRetry && this.tokens?.refresh_token) {
      await this._refreshToken();
      res = await doFetch();
    }
    if (allowNotFound && res.status === 404) return res;
    if (!res.ok) {
      // Honor Retry-After on throttling with one bounded retry.
      if (res.status === 429 || res.status === 503) {
        const wait = Number(res.headers.get('retry-after') || 2) * 1000;
        await aifsSleep(Math.min(wait, 10_000));
        res = await doFetch();
        if (allowNotFound && res.status === 404) return res;
        if (res.ok) return res;
      }
      const err = new Error(`Graph API error: ${res.status} ${res.statusText}`);
      err.status = res.status;
      try { err.body = await res.json(); err.message = err.body?.error?.message || err.message; } catch { /* */ }
      throw err;
    }
    return res;
  }

  /** Drive base for absolute paths: SharePoint library or user default drive. */
  _driveBase() {
    if (this.connection.site_id && this.connection.drive_id) {
      return `/sites/${this.connection.site_id}/drives/${this.connection.drive_id}`;
    }
    if (this.connection.drive_id) return `/drives/${this.connection.drive_id}`;
    return '/me/drive';
  }

  /** Drive base for a given logical path: id-anchors live in the member's own OneDrive
   *  (or, for a cross-drive anchor `id:{driveId}:{itemId}`, in the owner's drive). */
  _driveBaseFor(path) {
    if (!this._isAnchor(path)) return this._driveBase();
    const { driveId, id } = this._parseAnchor(path);
    if (driveId) return `/drives/${driveId}`;
    return this._anchorBase.get(id) || '/me/drive'; // finding 63 pin, else own drive
  }

  _isAnchor(path) {
    return typeof path === 'string' && path.startsWith('id:');
  }

  /**
   * Parse an id-anchor into { driveId, id, rel }.
   *   id:{itemId}[/rel]            → { driveId: null, id, rel }  (member's own /me/drive)
   *   id:{driveId}:{itemId}[/rel]  → { driveId, id, rel }        (cross-drive — an item
   *                                   shared from another member's OneDrive; C.1.3 crossdriveread)
   * Drive IDs and item IDs contain no ':' or '/', so the first ':' after `id:`
   * disambiguates the qualified (cross-drive) form from the bare (own-drive) form.
   */
  _parseAnchor(path) {
    const body = path.slice(3); // strip leading 'id:'
    const slash = body.indexOf('/');
    const head = slash === -1 ? body : body.slice(0, slash);
    const relRaw = slash === -1 ? '' : body.slice(slash + 1);
    const rel = relRaw ? this._normalizePath('/' + relRaw).slice(1) : '';
    const colon = head.indexOf(':');
    if (colon !== -1) {
      return { driveId: head.slice(0, colon), id: head.slice(colon + 1), rel };
    }
    return { driveId: null, id: head, rel };
  }

  /**
   * Build the Graph addresses for a logical path:
   *   { meta, child, content }  — metadata GET, /children, /content endpoints.
   */
  _addr(path) {
    if (this._isAnchor(path)) {
      const { id, rel } = this._parseAnchor(path);
      // Cross-drive anchor routes to /drives/{driveId}; bare anchor to the member's own
      // drive, or to the configured drive if _resolveAnchorDrive pinned it there (finding 63).
      const base = this._driveBaseFor(path);
      if (!rel) {
        return { meta: `${base}/items/${id}`, child: `${base}/items/${id}/children`, content: `${base}/items/${id}/content` };
      }
      const anchored = `${base}/items/${id}:/${rel}`;
      return { meta: anchored, child: `${anchored}:/children`, content: `${anchored}:/content` };
    }
    const db = this._driveBase();
    const norm = this._normalizePath(path);
    if (norm === '/') {
      return { meta: `${db}/root`, child: `${db}/root/children`, content: `${db}/root/content` };
    }
    const anchored = `${db}/root:${norm}`;
    return { meta: anchored, child: `${anchored}:/children`, content: `${anchored}:/content` };
  }

  async _statRaw(path) {
    await this._resolveAnchorDrive(path);
    try {
      const res = await this._graph(`${this._addr(path).meta}?$select=id,parentReference,folder`, { allowNotFound: true });
      if (res.status === 404) return null;
      return res.json();
    } catch { return null; }
  }

  async _resolveItemId(path) {
    // Resolve the anchor's drive first, even on a cache hit, so callers that then
    // use _driveBaseFor(path) address the drive the item actually lives on (finding 63).
    await this._resolveAnchorDrive(path);
    const trace = this._trace || NO_TRACE;
    const cached = this.pathCache.get(this._normalizePath(path));
    if (cached?.id) {
      trace.hit();
      if (trace.enabled) trace(`resolve ${path}: cache hit -> ${cached.id}`);
      return cached.id;
    }
    trace.miss();
    if (trace.enabled) trace(`resolve ${path}: cache miss`);
    const meta = await this._statRaw(path);
    if (!meta) return null;
    this.pathCache.set(this._normalizePath(path), {
      id: meta.id, type: meta.folder ? 'directory' : 'file',
    });
    return meta.id;
  }

  /**
   * Ensure a directory (and its ancestors) exists. Graph does not create
   * parents on a path-addressed PUT, so writes must call this on the parent.
   * Idempotent and 409-tolerant for concurrent creators.
   */
  async _ensureDir(dirPath) {
    // Root / anchor-root always exist (the anchor item is the member space root).
    if (this._isAnchor(dirPath)) {
      const m = /^id:([^/]+)(?:\/(.*))?$/.exec(dirPath);
      if (!m[2]) return; // bare id: anchor — assumed to exist
    } else if (this._normalizePath(dirPath) === '/') {
      return;
    }

    const trace = this._trace || NO_TRACE;
    if (await this._statRaw(dirPath)) {
      if (trace.enabled) trace(`ensure ${dirPath}: exists`);
      return;
    }

    const parent = this._parentPath(dirPath);
    await this._ensureDir(parent);

    const name = this._fileName(dirPath);
    try {
      const res = await this._graph(`${this._addr(parent).child}`, {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ name, folder: {}, '@microsoft.graph.conflictBehavior': 'fail' }),
      });
      if (trace.enabled) {
        let id = null;
        try { id = (await res.json())?.id ?? null; } catch { /* no body */ }
        trace(`ensure ${dirPath}: created folder ${id ?? '(id not returned)'}`);
      }
    } catch (err) {
      if (err instanceof AifsError) throw err;
      if (err.status === 409) return; // 409 = already created by a concurrent writer
      // 2.9.0 (C2 #18): a permission refusal is "You don't have permission to create files
      // in {folder}" (ACCESS_DENIED, action create), naming the folder the new folder was
      // refused in; other errors are mapped as usual.
      if (err.status === 403 && classify403(err) === 'permission') throw new CreateDeniedError(parent, dirPath);
      this._handleGraphError(err, dirPath);
    }
  }

  // ─── Token management ────────────────────────────────────────────────

  async _ensureAuth() {
    if (!this.tokens || !this.tokens.access_token) {
      throw new NotAuthenticatedError('no_credential');
    }
    if (this.tokens.expires_at && (this.tokens.expires_at - 300_000) < Date.now()) {
      if (this.tokens.refresh_token) await this._refreshToken();
      else throw new NotAuthenticatedError('expired');
    }
  }

  async _refreshToken() {
    // Under the credential lock: re-read the store first, because another process may already
    // have rotated the refresh token (bug c1a2). Only refresh if the stored token still needs it.
    // Skip the refresh only when another process saved a DIFFERENT, still-valid token while we
    // waited. If the token on disk is the one this process already held, refresh anyway: that
    // token may have been rejected (e.g. a refresh after a 401), not merely expired (bug c1a2 review).
    //
    // Every failure is classified (2.9.0, part A §4.2; same rules as Google Drive): a rejected
    // refresh token (invalid_grant) is 'expired' with the plain message; DNS, timeouts, resets and
    // undici connect errors, and a 5xx or 429 from the token endpoint are 'network_error'; a 407 or
    // a certificate error is 'tls_or_proxy_error'; a local write failure (the store, or the lock
    // file in a read-only credential folder) is 'credential_write_failed'; any other refusal
    // (invalid_client, unauthorized_client) is 'refresh_failed'. Only expired and refresh_failed
    // set needs_auth.
    const heldAccessToken = this.tokens ? this.tokens.access_token : undefined;
    const fail = (reason, err) => {
      if (reason === 'expired') return rejectedSignInError(err?.refresh_detail || err?.message || null);
      const e = new NotAuthenticatedError(reason);
      const detail = err?.message || String(err || 'unknown error');
      e.message = `Token refresh failed (${reason}): ${detail}`;
      e.details.refresh_reason = reason;
      e.details.refresh_detail = detail;
      e.details.needs_auth = refreshNeedsAuth(reason);
      return e;
    };
    try {
      await this._withCredentialLock(async () => {
        try {
          const onDisk = JSON.parse(await readFile(this.credentialPath, 'utf-8'));
          if (onDisk && onDisk.access_token) this.tokens = onDisk;
        } catch { /* missing or unreadable: keep what we have */ }
        if (this.tokens && this.tokens.access_token && this.tokens.access_token !== heldAccessToken
            && this.tokens.expires_at && (this.tokens.expires_at - 300_000) >= Date.now()) {
          return; // another process refreshed while we waited
        }
        if (!this.tokens || !this.tokens.refresh_token) {
          // No refresh token: a sign-in is needed, and it is never reclassified (part A §4.2).
          const e = new NotAuthenticatedError('expired');
          e.details.refresh_reason = 'expired';
          e.details.needs_auth = true;
          throw e;
        }
        const tenant = this.connection.tenant_id;
        const tokenUrl = `https://login.microsoftonline.com/${tenant}/oauth2/v2.0/token`;
        const body = new URLSearchParams({
          client_id: this.connection.client_id,
          grant_type: 'refresh_token',
          refresh_token: this.tokens.refresh_token,
          scope: SCOPES,
        });
        let res;
        try {
          res = await fetch(tokenUrl, {
            method: 'POST',
            headers: { 'Content-Type': 'application/x-www-form-urlencoded' },
            body: body.toString(),
          });
        } catch (err) {
          throw fail(classifyRefreshError(err), err);
        }
        if (!res.ok) {
          const err = await res.json().catch(() => ({}));
          // invalid_grant: the stored refresh token was already spent or revoked, e.g. rotated by
          // a copy of this sign-in used somewhere else. Say so plainly (bug c1a2).
          const reason = classifyTokenResponse({ status: res.status, body: err });
          if (reason === 'expired') {
            throw rejectedSignInError(`Microsoft: ${err.error}${err.error_codes ? ` (AADSTS${err.error_codes[0]})` : ''}`);
          }
          throw fail(reason, {
            message: err.error_description || err.error || res.statusText || 'unknown error',
            status: res.status,
          });
        }
        const data = await res.json();
        this.tokens = {
          access_token: data.access_token,
          refresh_token: data.refresh_token || this.tokens.refresh_token,
          expires_at: Date.now() + data.expires_in * 1000,
        };
        try {
          await this._writeCredential(this.tokens);
        } catch (err) {
          throw fail('credential_write_failed', err);
        }
      });
    } catch (err) {
      if (err instanceof AifsError) throw err; // classified above, or CredentialLockBusyError
      // Taking the lock failed (e.g. EACCES / EPERM / EROFS from a read-only credential
      // folder): credential_write_failed, never a sign-in problem (part A §4.6).
      throw fail(classifyRefreshError(err), err);
    }
  }

  /** Run fn while holding the credential-store lock (bug c1a2). */
  async _withCredentialLock(fn) {
    const lockFile = `${this.credentialPath}.lock`;
    await mkdir(dirname(lockFile), { recursive: true });
    _installCredExitHandler();
    const deadline = Date.now() + (this._credLockTimeoutMs || CRED_LOCK_TIMEOUT_MS); // overridable in tests
    let held = false;
    while (!held) {
      if (Date.now() > deadline) throw new CredentialLockBusyError(lockFile);
      const ticket = randomUUID();
      const claim = JSON.stringify({ pid: process.pid, nonce: CRED_PROC_NONCE, ticket, ts: Date.now() });
      try {
        const fh = await open(lockFile, 'wx');
        await fh.writeFile(claim); await fh.close();
        held = true; break;
      } catch (e) { if (e.code !== 'EEXIST') throw e; }
      let breakable;
      try {
        breakable = credLockIsBreakable(JSON.parse(await readFile(lockFile, 'utf-8')));
      } catch {
        // Unreadable or empty: possibly a claim being written right now. Only take it over if the
        // file hasn't changed for longer than the stale window.
        try { breakable = (Date.now() - (await stat(lockFile)).mtimeMs) > CRED_LOCK_STALE_MS; } catch { breakable = false; }
      }
      if (breakable) {
        try {
          await writeFile(lockFile, claim);
          await new Promise((r) => setTimeout(r, CRED_LOCK_CONFIRM_MS));
          const now = JSON.parse(await readFile(lockFile, 'utf-8'));
          if (now && now.ticket === ticket) { held = true; break; }
        } catch { /* lost the race or unreadable: wait and try again */ }
      }
      await new Promise((r) => setTimeout(r, CRED_LOCK_POLL_MS + Math.floor(Math.random() * 50)));
    }
    _heldCredLocks.add(lockFile);
    try {
      return await fn();
    } finally {
      _heldCredLocks.delete(lockFile);
      try { await writeFile(lockFile, _credReleaseMarker()); } catch { /* harmless */ }
    }
  }

  async _getUserEmail({ noAuthRetry = false } = {}) {
    try {
      const res = await this._graph('/me?$select=mail,userPrincipalName', { noAuthRetry });
      const data = await res.json();
      return data.mail || data.userPrincipalName || 'unknown';
    } catch { return 'unknown'; }
  }

  async _writeCredential(tokens) {
    await mkdir(dirname(this.credentialPath), { recursive: true });
    await writeFile(this.credentialPath, JSON.stringify(tokens, null, 2), 'utf-8');
  }

  // ─── Path helpers (id-anchor aware) ──────────────────────────────────

  _normalizePath(path) {
    if (this._isAnchor(path)) {
      const m = /^id:([^/]+)(?:\/(.*))?$/.exec(path);
      const rel = m[2] ? m[2].replace(/^\/+/, '').replace(/\/+$/, '').replace(/\/+/g, '/') : '';
      return rel ? `id:${m[1]}/${rel}` : `id:${m[1]}`;
    }
    let p = '/' + path.replace(/^\/+/, '').replace(/\/+$/, '');
    p = p.replace(/\/+/g, '/');
    if (p === '') p = '/';
    return p;
  }

  _parentPath(path) {
    if (this._isAnchor(path)) {
      const norm = this._normalizePath(path);
      const m = /^id:([^/]+)(?:\/(.*))?$/.exec(norm);
      if (!m[2]) return norm; // bare anchor is its own parent (root)
      const segs = m[2].split('/');
      segs.pop();
      return segs.length ? `id:${m[1]}/${segs.join('/')}` : `id:${m[1]}`;
    }
    const norm = this._normalizePath(path);
    const i = norm.lastIndexOf('/');
    return i <= 0 ? '/' : norm.slice(0, i);
  }

  _fileName(path) {
    const norm = this._normalizePath(path);
    return norm.slice(norm.lastIndexOf('/') + 1);
  }

  _handleGraphError(err, path) {
    // Typed errors pass through (2.9.0: a renewal inside _graph can throw a classified
    // NOT_AUTHENTICATED or credential_lock_busy, which must not become BACKEND_ERROR).
    if (err instanceof AifsError) throw err;
    const status = err.status || err.response?.status;
    switch (status) {
      case 401: throw rejectedSignInError(null);
      case 403: {
        // Only a permission refusal is ACCESS_DENIED; a 403 for throttling or quota is
        // BACKEND_ERROR with Graph's reason (part E §2.1 classify403, §7).
        const kind = classify403(err);
        if (kind === 'permission') throw new AccessDeniedError(path);
        const reason = errorReason(err) || kind;
        throw new BackendError(`Microsoft Graph refused the request (${reason}): ${err.message}`, err, { reason, path });
      }
      case 404: throw new FileNotFoundError(path);
      case 412: throw new RevisionConflictError(path, undefined, undefined);
      default:
        throw new BackendError(`Microsoft Graph API error (${status ?? 'unknown'}): ${err.message}`, err);
    }
  }

  /** A Graph URL for the verbose trace: no host, query string cut at 80 characters. */
  _traceUrl(url) {
    let p = String(url).replace(/^https:\/\/[^/]+/, '');
    if (p.startsWith('/v1.0/')) p = p.slice(5);
    const q = p.indexOf('?');
    if (q !== -1 && p.length - q > 80) p = `${p.slice(0, q + 80)}...`;
    return p;
  }

  /** Verbose trace (part E §4.6). The executor passes the library's createTrace(); default no-op. */
  setTrace(trace) {
    this._trace = trace && typeof trace === 'function' ? trace : NO_TRACE;
  }
}
