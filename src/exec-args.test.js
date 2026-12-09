// 2.9.0 (core 4.3.0 part E §4.6, §5.3; E8): the executor refuses an argument a tool doesn't
// take before configuration, sign-in or any network call. Child processes with
// AIFS_CONFIG_PATH pointing at a missing file: a refused call is INVALID_ARGS, never
// CONFIG_ERROR; a valid call gets past the check (and then fails on the config).
import { test } from 'node:test';
import assert from 'node:assert/strict';
import { spawnSync } from 'node:child_process';
import { fileURLToPath } from 'node:url';
import { readFileSync } from 'node:fs';
import os from 'node:os';
import path from 'node:path';

const here = path.dirname(fileURLToPath(import.meta.url));
const EXEC = path.join(here, 'exec.mjs');
const WRAPPER = path.join(here, 'aifs-exec.sh');

function run(...argv) {
  const r = spawnSync(process.execPath, ['--no-warnings', EXEC, ...argv], {
    encoding: 'utf8',
    env: { ...process.env, AIFS_CONFIG_PATH: path.join(os.tmpdir(), 'aifs-no-such-dir', 'agent-index.json'), AIFS_VERBOSE: '' },
  });
  let out = null;
  try { out = JSON.parse(r.stdout); } catch { out = { raw: r.stdout }; }
  return { code: r.status, out, stderr: r.stderr };
}

test('aifs_read {pth} -> exit 1, INVALID_ARGS with path suggested (not CONFIG_ERROR: the check runs first)', () => {
  const r = run('aifs_read', '{"pth":"/x"}');
  assert.equal(r.code, 1);
  assert.equal(r.out.error, 'INVALID_ARGS');
  assert.equal(r.out.suggestions.pth, 'path');
  assert.deepEqual(r.out.accepted, ['path', 'encoding']);
  assert.equal(r.out.tool, 'aifs_read');
});

test('aifs_search {scope, query} -> suggestion name_contains', () => {
  const r = run('aifs_search', '{"scope":"/s","query":"p"}');
  assert.equal(r.out.error, 'INVALID_ARGS');
  assert.equal(r.out.suggestions.query, 'name_contains');
});

test('arrays are refused as arrays, never reshaped into objects', () => {
  const a = run('aifs_read', '[]');
  assert.equal(a.out.error, 'INVALID_ARGS'); assert.match(a.out.message, /must be a JSON object, got an array/);
  const b = run('aifs_read', '["x"]');
  assert.match(b.out.message, /must be a JSON object, got an array/);
  assert.doesNotMatch(b.out.message, /`0`/);
});

test('valid calls get past the check: CONFIG_ERROR on the missing config (incl. read encoding base64 and share inherit)', () => {
  for (const [tool, args] of [
    ['aifs_read', '{"path":"/x"}'],
    ['aifs_read', '{"path":"/x","encoding":"base64"}'],
    ['aifs_share', '{"path":"/x","subject":"a@b.com","role":"reader","inherit":false}'],
    ['aifs_resolve_identity', '{"email":"a@b.com"}'],
  ]) {
    const r = run(tool, args);
    assert.equal(r.out.error, 'CONFIG_ERROR', `${tool} ${args}: ${JSON.stringify(r.out)}`);
  }
});

test('a content-source duplicate warns on stderr and runs', () => {
  const r = run('aifs_write', '{"path":"/x","content":"a","content_file":"/f"}');
  assert.match(r.stderr, /aifs-exec: warning: aifs_write: more than one content source given/);
  assert.equal(r.out.error, 'CONFIG_ERROR');
});

test('--help JSON: the refusal sentence, the raw-bytes sentence, aifs_read {path, encoding?}, the sign-in notes', () => {
  const r = spawnSync(process.execPath, ['--no-warnings', EXEC, '--help'], { encoding: 'utf8' });
  const help = JSON.parse(r.stdout);
  const text = JSON.stringify(help);
  assert.match(text, /refused \(INVALID_ARGS\)/);
  assert.match(text, /the raw bytes themselves/);
  assert.equal(help.arguments.aifs_read, '{path, encoding?: "base64"}');
  assert.match(text, /whole address/); assert.match(text, /bare code is refused/);
  assert.match(text, /auth_reason/); assert.match(text, /saved_identity/);
  assert.match(text, /listing_version 2/);
});

test('aifs-exec.sh --help heredoc: refusal, raw bytes, whole address, bare code, auth_reason', () => {
  const sh = readFileSync(WRAPPER, 'utf8');
  const heredoc = sh.slice(sh.indexOf("<<'HELP'"), sh.indexOf('\nHELP\n'));
  assert.match(heredoc, /refused \(INVALID_ARGS\)/);
  assert.match(heredoc, /raw\s+bytes themselves/);
  assert.match(heredoc, /\{path, encoding\?: "base64"\}/);
  assert.match(heredoc, /whole\s+address/); assert.match(heredoc, /bare code is refused/);
  assert.match(heredoc, /auth_reason/); assert.match(heredoc, /saved_identity/);
  assert.doesNotMatch(heredoc, /An unknown argument is\s+ignored/);
});
