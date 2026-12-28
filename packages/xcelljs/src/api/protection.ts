import type { RecordedPassword, SheetPermissions } from '../codec/protection';
import type { WorksheetPart } from '../codec/worksheet';

import {
  DEFAULT_PERMISSIONS,
  MAX_PASSWORD_LENGTH,
  MAX_SPIN_COUNT,
  PERMISSION_NAMES,
  SPIN_COUNT,
  readSheetProtection,
  writeSheetProtection,
} from '../codec/protection';
import { XcellError } from '../util/errors';

export { MAX_SPIN_COUNT, SPIN_COUNT };
export type { RecordedPassword };

/** A protected sheet's permissions, and whether a password is set. */
export interface SheetProtection extends SheetPermissions {
  readonly hasPassword: boolean;
  /**
   * The password hash the file records, where it is in the modern form.
   * A sheet carrying only Excel's old 16-bit `password` has
   * `hasPassword` true and none of this, and a file may name only some
   * of the four. Give it to {@link ProtectOptions.recordedPassword} to
   * protect another sheet with the same password.
   */
  readonly recordedPassword?: RecordedPassword;
}

/**
 * How to protect a sheet. Permissions not given take Excel's Protect Sheet
 * defaults (only selecting cells is allowed). `password` sets a new
 * password (`''` for none); without it, a password already set stays.
 */
export interface ProtectOptions extends Partial<SheetPermissions> {
  readonly password?: string;
  /**
   * How many times the password is hashed (`spinCount`, default
   * {@link SPIN_COUNT}, at most {@link MAX_SPIN_COUNT}): more makes it
   * slower to guess, and slower to set and to open. The hashing runs
   * where this is called, so a large count takes that long. Only used
   * with a new `password`.
   */
  readonly spinCount?: number;
  /**
   * A hash another sheet already records ({@link
   * SheetProtection.recordedPassword}), to protect this sheet with the
   * same password without knowing it. Nothing is hashed here, so this
   * costs nothing however large its `spinCount`. Its `algorithm`,
   * `hash` and `spinCount` must all be there — Excel drops a protection
   * that names only some of them — while `salt` may be left out. Not
   * with `password`.
   */
  readonly recordedPassword?: RecordedPassword;
}

export function readProtection(
  part: WorksheetPart,
): SheetProtection | undefined {
  const protection = readSheetProtection(part.section('sheetProtection'));
  return (
    protection && {
      ...protection.permissions,
      hasPassword: protection.hasPassword,
      ...(protection.recordedPassword === undefined
        ? {}
        : { recordedPassword: protection.recordedPassword }),
    }
  );
}

export function protect(part: WorksheetPart, options: ProtectOptions): void {
  if (typeof options !== 'object' || options === null)
    throw new TypeError('protection options must be an object');
  const permissions: Record<string, boolean> = { ...DEFAULT_PERMISSIONS };
  for (const name of PERMISSION_NAMES) {
    const value = options[name];
    if (value === undefined) continue;
    if (typeof value !== 'boolean')
      throw new TypeError(`${name} must be true or false`);
    permissions[name] = value;
  }
  const { password, spinCount, recordedPassword } = options;
  if (recordedPassword !== undefined) {
    if (password !== undefined)
      throw new XcellError(
        'give a password or a recorded one, not both: a recorded hash is already made',
      );
    checkRecorded(recordedPassword);
  }
  if (password !== undefined) {
    if (typeof password !== 'string')
      throw new TypeError('password must be a string');
    if (password.length > MAX_PASSWORD_LENGTH)
      throw new XcellError(
        `a password allows ${MAX_PASSWORD_LENGTH} characters`,
      );
  }
  if (
    spinCount !== undefined &&
    (!Number.isInteger(spinCount) ||
      spinCount < 0 ||
      spinCount > MAX_SPIN_COUNT)
  )
    throw new XcellError(
      `spinCount must be a whole number from 0 to ${MAX_SPIN_COUNT}, not ${spinCount}`,
    );
  part.replaceSection(
    'sheetProtection',
    writeSheetProtection(
      part.section('sheetProtection'),
      part.ns,
      permissions as unknown as SheetPermissions,
      password,
      spinCount,
      recordedPassword,
    ),
  );
}

/**
 * A recorded hash goes into the file much as it is given: Excel opens a
 * sheet whose hash it cannot have made, and an unknown `algorithmName`
 * or a missing salt does not stop it either (measured 16.115.2,
 * 2026-12-07). What it will not take is a half-written one — without
 * `algorithmName`, `hashValue` and `spinCount` together it drops the
 * whole `<sheetProtection>` and leaves the sheet unprotected, rewriting
 * the workbook as it opens it — so that much is required here.
 */
function checkRecorded(recorded: RecordedPassword): void {
  const { algorithm, hash, spinCount } = recorded;
  if (algorithm === undefined) throw halfWritten('algorithm');
  if (hash === undefined) throw halfWritten('hash');
  if (spinCount === undefined) throw halfWritten('spinCount');
  for (const name of ['algorithm', 'hash', 'salt'] as const) {
    const value = recorded[name];
    if (value === undefined) continue;
    if (typeof value !== 'string')
      throw new TypeError(`a recorded password's ${name} must be a string`);
    // `hashValue` and `saltValue` are `xsd:base64Binary` ([MS-OI29500]
    // 2.1.1595). Excel opens a file that says otherwise (16.115.2
    // measured, 2026-12-07), but nothing else promises to.
    if (name !== 'algorithm' && !BASE64.test(value))
      throw new XcellError(
        `a recorded password's ${name} is written as base64, not ${JSON.stringify(value)}`,
      );
  }
  if (
    !Number.isInteger(spinCount) ||
    spinCount < 0 ||
    spinCount > MAX_SPIN_COUNT
  )
    throw new XcellError(
      `spinCount must be a whole number from 0 to ${MAX_SPIN_COUNT}, not ${spinCount}`,
    );
}

/** What to say when the three Excel needs together are not all there. */
function halfWritten(name: string): XcellError {
  return new XcellError(
    `a recorded password needs its algorithm, hash and spinCount together, and has no ${name}: Excel drops a protection that holds only some of them`,
  );
}

/**
 * `xsd:base64Binary` as the schema spells it (XML Schema Part 2, 3.2.16):
 * groups of four, a single space allowed after any character, and the
 * character before the padding carrying only the bits that are left —
 * so `AB==` is not one of these, and `QU JD` is. Each piece matches at
 * most one character, and a space cannot be a character of the
 * alphabet, so there is nothing here to backtrack over.
 */
const B64 = '[A-Za-z0-9+/] ?';
const B16 = '[AEIMQUYcgkosw048] ?';
const B04 = '[AQgw] ?';
const BASE64 = new RegExp(
  `^(?:(?:${B64}){4})*(?:(?:${B64}){3}[A-Za-z0-9+/]|(?:${B64}){2}${B16}=|${B64}${B04}= ?=)?$`,
);

export function unprotect(part: WorksheetPart): void {
  if (part.section('sheetProtection') !== undefined)
    part.replaceSection('sheetProtection', '');
}
