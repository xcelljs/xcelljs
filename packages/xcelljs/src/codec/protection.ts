import type { Spelling } from './namespace';

import { sha512 } from '../util/sha512';
import { isTrue } from './attributes';
import { readAttributes, writeAttributes } from './print';

/**
 * Sheet protection (`<sheetProtection>`) and Excel's password hash. The
 * hash keeps a casual user from turning protection off in Excel; it is not
 * encryption, and the file's contents stay readable.
 */

/** Excel's iteration count for a new password hash. */
export const SPIN_COUNT = 100_000;

/** `spinCount` is an unsigned 32-bit number ([MS-OI29500] / ECMA-376). */
export const MAX_SPIN_COUNT = 4_294_967_295;

/** Excel's limit for a protection password. */
export const MAX_PASSWORD_LENGTH = 255;

/**
 * Excel's modern password hash (ISO/IEC 29500-1 §18.2.29 with SHA-512): H0 =
 * SHA-512(salt ‖ UTF-16LE password), then Hn = SHA-512(Hn-1 ‖ n as a 32-bit
 * little-endian integer), `spinCount` times.
 */
export function hashPassword(
  password: string,
  salt: Uint8Array,
  spinCount: number,
): Uint8Array {
  const input = new Uint8Array(salt.length + password.length * 2);
  input.set(salt);
  for (let i = 0; i < password.length; i++) {
    const code = password.charCodeAt(i);
    input[salt.length + i * 2] = code & 0xff;
    input[salt.length + i * 2 + 1] = code >>> 8;
  }
  let hash = sha512(input);
  const next = new Uint8Array(68);
  for (let i = 0; i < spinCount; i++) {
    next.set(hash);
    next[64] = i & 0xff;
    next[65] = (i >>> 8) & 0xff;
    next[66] = (i >>> 16) & 0xff;
    next[67] = i >>> 24;
    hash = sha512(next);
  }
  return hash;
}

/** The attributes recording a new password: SHA-512 with a random salt. */
export function passwordAttributes(
  password: string,
  spinCount = SPIN_COUNT,
): [string, string][] {
  const salt = new Uint8Array(16);
  globalThis.crypto.getRandomValues(salt);
  return [
    ['algorithmName', 'SHA-512'],
    ['hashValue', base64(hashPassword(password, salt, spinCount))],
    ['saltValue', base64(salt)],
    ['spinCount', String(spinCount)],
  ];
}

/** Every attribute that records a password, the legacy 16-bit `password` included. */
export const PASSWORD_ATTRIBUTES = [
  'password',
  'algorithmName',
  'hashValue',
  'saltValue',
  'spinCount',
] as const;

/** What users may still do on a protected sheet (Excel's Protect Sheet checkboxes). */
export interface SheetPermissions {
  readonly selectLockedCells: boolean;
  readonly selectUnlockedCells: boolean;
  readonly formatCells: boolean;
  readonly formatColumns: boolean;
  readonly formatRows: boolean;
  readonly insertColumns: boolean;
  readonly insertRows: boolean;
  readonly insertHyperlinks: boolean;
  readonly deleteColumns: boolean;
  readonly deleteRows: boolean;
  readonly sort: boolean;
  readonly autoFilter: boolean;
  readonly pivotTables: boolean;
  readonly editObjects: boolean;
  readonly editScenarios: boolean;
}

/**
 * Each permission's attribute, which is `1` when the action is *locked*,
 * and whether the action is allowed when the attribute is absent (the
 * schema default, which is not Excel's checkbox default for objects and
 * scenarios).
 */
const PERMISSIONS: readonly [keyof SheetPermissions, string, boolean][] = [
  ['selectLockedCells', 'selectLockedCells', true],
  ['selectUnlockedCells', 'selectUnlockedCells', true],
  ['formatCells', 'formatCells', false],
  ['formatColumns', 'formatColumns', false],
  ['formatRows', 'formatRows', false],
  ['insertColumns', 'insertColumns', false],
  ['insertRows', 'insertRows', false],
  ['insertHyperlinks', 'insertHyperlinks', false],
  ['deleteColumns', 'deleteColumns', false],
  ['deleteRows', 'deleteRows', false],
  ['sort', 'sort', false],
  ['autoFilter', 'autoFilter', false],
  ['pivotTables', 'pivotTables', false],
  ['editObjects', 'objects', true],
  ['editScenarios', 'scenarios', true],
];

/** Excel's Protect Sheet defaults: only selecting cells is allowed. */
export const DEFAULT_PERMISSIONS: SheetPermissions = Object.fromEntries(
  PERMISSIONS.map(([key]) => [key, key.startsWith('select')]),
) as unknown as SheetPermissions;

export const PERMISSION_NAMES: readonly (keyof SheetPermissions)[] =
  PERMISSIONS.map(([key]) => key);

/**
 * A password hash a file records, as the file spells it. Copying one from
 * one sheet to another protects both with the same password without
 * anyone knowing it; the hash itself cannot be turned back into one.
 */
export interface RecordedPassword {
  /** `algorithmName`: the hash Excel used, such as `SHA-512`. */
  readonly algorithm: string | undefined;
  /** `hashValue`: the hash itself, base64. */
  readonly hash: string | undefined;
  /** `saltValue`: the salt it was made with, base64. */
  readonly salt: string | undefined;
  /** `spinCount`: how many times it was hashed. */
  readonly spinCount: number | undefined;
}

/**
 * Each part of a recorded password and the attribute it is written as.
 * Every one of them may be missing: a file says what it says, and a
 * copy of it should say the same, no more (a `hashValue=""` nobody
 * wrote would make a sheet look password-protected).
 */
export const RECORDED: readonly [keyof RecordedPassword, string][] = [
  ['algorithm', 'algorithmName'],
  ['hash', 'hashValue'],
  ['salt', 'saltValue'],
  ['spinCount', 'spinCount'],
];

/** The sheet's protection, or `undefined` when it is not protected. */
export function readSheetProtection(markup: string | undefined):
  | {
      permissions: SheetPermissions;
      hasPassword: boolean;
      recordedPassword: RecordedPassword | undefined;
    }
  | undefined {
  const attributes = readAttributes(markup);
  if (!isTrue(attributes.get('sheet'))) return undefined;
  const permissions: Record<string, boolean> = {};
  for (const [key, attribute, allowedByDefault] of PERMISSIONS) {
    const value = attributes.get(attribute);
    permissions[key] = value === undefined ? allowedByDefault : !isTrue(value);
  }
  const spins = Number(attributes.get('spinCount'));
  // Excel's old 16-bit `password` is not one of these: there is nothing
  // in it to copy to another sheet.
  const recorded = RECORDED.some(([, name]) => attributes.has(name));
  return {
    permissions: permissions as unknown as SheetPermissions,
    hasPassword: attributes.has('hashValue') || attributes.has('password'),
    recordedPassword: recorded
      ? {
          algorithm: attributes.get('algorithmName'),
          hash: attributes.get('hashValue'),
          salt: attributes.get('saltValue'),
          spinCount: Number.isInteger(spins) ? spins : undefined,
        }
      : undefined,
  };
}

/**
 * `<sheetProtection>` protecting the sheet with these permissions. A new
 * `password` replaces the recorded one (`''` removes it); `undefined`
 * keeps it. Attributes xcelljs does not model stay.
 */
export function writeSheetProtection(
  markup: string | undefined,
  ns: Spelling,
  permissions: SheetPermissions,
  password: string | undefined,
  spinCount?: number,
  recorded?: RecordedPassword,
): string {
  const changes = new Map<string, string | undefined>([['sheet', '1']]);
  for (const [key, attribute, allowedByDefault] of PERMISSIONS) {
    const allowed = permissions[key];
    // Written only where it differs from the schema default.
    changes.set(
      attribute,
      allowed === allowedByDefault ? undefined : allowed ? '0' : '1',
    );
  }
  if (recorded !== undefined) {
    for (const name of PASSWORD_ATTRIBUTES) changes.set(name, undefined);
    // Only what the recorded password holds is written, so a copy of
    // one says exactly what its file said.
    for (const [key, name] of RECORDED) {
      const value = recorded[key];
      if (value !== undefined) changes.set(name, String(value));
    }
  } else if (password !== undefined) {
    for (const name of PASSWORD_ATTRIBUTES) changes.set(name, undefined);
    if (password)
      for (const [name, value] of passwordAttributes(password, spinCount))
        changes.set(name, value);
  }
  return writeAttributes(markup, ns, 'sheetProtection', changes);
}

const ALPHABET =
  'ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789+/';

export function base64(bytes: Uint8Array): string {
  let out = '';
  for (let i = 0; i < bytes.length; i += 3) {
    const a = bytes[i]!;
    const b = bytes[i + 1];
    const c = bytes[i + 2];
    out += ALPHABET[a >> 2]!;
    out += ALPHABET[((a & 3) << 4) | ((b ?? 0) >> 4)]!;
    out += b === undefined ? '=' : ALPHABET[((b & 15) << 2) | ((c ?? 0) >> 6)]!;
    out += c === undefined ? '=' : ALPHABET[c & 63]!;
  }
  return out;
}
