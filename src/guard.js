// borrowed-from: bareguard src/primitives/fs.js@30e5904 (resolveWithSymlinks, rootOf, within, norm, the
// "nearest existing ancestor + tail" walk) and src/primitives/fs-config.js@30e5904 (the entry rules:
// a path must be a non-empty string, must not start with "~", must be absolute).
// Cut down to ONE rule: a path handed to bareoffice must never resolve inside the store home.
// Local change: a backslash is a path separator only on Windows (toSlash); on POSIX it is an ordinary
// filename character, so `a\b.docx` and `a/b.docx` are two different files.
// Gone from the original: scopes, deny lists, the read/write distinction, config caching. The store
// is closed to reads and writes alike, so there is no mode to pass.
//
// Rules (nothing inferred, anything unclear is a deny):
//  - the path is a non-empty string, not "~..." and absolute (never canonicalized from a relative form)
//  - it is resolved with realpath of its nearest EXISTING ancestor plus the not-yet-existing tail, fresh on
//    every call (no cache: a link can be retargeted between two calls)
//  - a dangling symlink, an ELOOP cycle, EACCES/EPERM or any other error on the walk is a deny
//  - the RESOLVED path inside the (resolved) store home is a deny, so a symlink into the store is caught
import path from 'node:path';
import fs from 'node:fs';
import os from 'node:os';

/** Where the audit store lives: BAREOFFICE_HOME, else ~/.bareoffice. Must be absolute. Read on every call. */
export function storeHome() {
  const h = process.env.BAREOFFICE_HOME || path.join(os.homedir(), '.bareoffice');
  if (!path.isAbsolute(h)) throw new Error(`BAREOFFICE_HOME must be an absolute path: ${h}`);
  return h;
}

/**
 * Forward-slash form of a path: `\` is a separator only on Windows; on POSIX it is a filename character.
 * `win` is a parameter only so a test can reach the Windows branch on any platform.
 * @param {string} p
 */
export const toSlash = (p, win = process.platform === 'win32') => (win ? p.replace(/\\/g, '/') : p);

/** @param {string} p */
const norm = (p) => path.posix.normalize(toSlash(p));

/** `p` is `base` itself or a path under `base`; both already normalized. */
function within(p, base) {
  let b = base;
  if (b === '/') return p.startsWith('/');
  if (b.endsWith('/')) b = b.slice(0, -1);
  return p === b || p.startsWith(`${b}/`);
}

// An honest path is a handful of segments deep; 200 is far past that and stands in for a loop the platform did not report.
const MAX_WALK = 200;
const WIN_DRIVE_ROOT = /^[A-Za-z]:\//;
const UNC_ROOT = /^\/\/[^/]+\/[^/]+\//;

/** The root prefix of a normalized absolute path (a drive letter or UNC share on Windows, `/` elsewhere), or null. */
function rootOf(p) {
  const win = WIN_DRIVE_ROOT.exec(p);
  if (win) return win[0];
  const unc = UNC_ROOT.exec(p);
  if (unc) return unc[0];
  return p.startsWith('/') ? '/' : null;
}

/**
 * Resolve via realpath of the nearest EXISTING ancestor, then reattach the missing tail
 * (a component that does not exist yet cannot be a symlink).
 * @param {string} absPath normalized absolute posix-style path
 * @returns {{resolved: string} | {error: string}}
 */
function resolveWithSymlinks(absPath) {
  const root = rootOf(absPath);
  if (root === null) return { error: 'EINVAL' };
  let testPath = absPath;
  const tail = [];
  for (let i = 0; i <= MAX_WALK; i += 1) {
    let lst;
    try {
      lst = fs.lstatSync(testPath);
    } catch (e) {
      const code = e.code || 'EUNKNOWN';
      if (code === 'ELOOP') return { error: 'ELOOP' };
      if (code === 'EACCES' || code === 'EPERM') return { error: 'EACCES' };
      if (code !== 'ENOENT' && code !== 'ENOTDIR') return { error: code };
      if (testPath === root) return { resolved: root + tail.join('/') };
      const parts = testPath.slice(root.length).split('/').filter((s) => s !== '');
      const last = parts.pop();
      if (last !== undefined) tail.unshift(last);
      testPath = parts.length ? root + parts.join('/') : root;
      continue;
    }
    try {
      const real = norm(fs.realpathSync(testPath));
      return { resolved: tail.length ? path.posix.join(real, ...tail) : real };
    } catch (e) {
      const code = e.code || 'EUNKNOWN';
      if (code === 'ELOOP') return { error: 'ELOOP' };
      if (code === 'EACCES' || code === 'EPERM') return { error: 'EACCES' };
      // an existing symlink whose target chain breaks further along is dangling; anything else is its own error
      return { error: lst.isSymbolicLink() ? 'DANGLING' : code };
    }
  }
  return { error: 'ELOOP' };
}

/**
 * The one path guard. Every path an agent hands to bareoffice goes through here (D15).
 * Returns the resolved real path to use from then on; throws when the path is not allowed.
 * @param {unknown} raw
 * @returns {string}
 */
export function guardPath(raw) {
  if (typeof raw !== 'string') throw new Error(`path denied: not a string (${typeof raw})`);
  if (raw === '') throw new Error('path denied: empty string');
  if (raw.startsWith('~')) throw new Error(`path denied: must not use "~": ${raw}`);
  if (!path.isAbsolute(raw)) throw new Error(`path denied: must be absolute: ${raw}`);
  const target = resolveWithSymlinks(norm(raw));
  if ('error' in target) throw new Error(`path denied: could not resolve ${raw}: ${target.error}`);
  const store = resolveWithSymlinks(norm(storeHome()));
  if ('error' in store) throw new Error(`path denied: could not resolve the store home: ${store.error}`);
  if (within(target.resolved, store.resolved)) throw new Error(`path denied: ${raw} is inside the bareoffice store`);
  return path.normalize(target.resolved);
}
