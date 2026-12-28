import type {
  Worksheet as CoreWorksheet,
  RecordedPassword,
  SheetPermissions,
  SheetProtection,
} from '@xcelljs/core';

import { XcellError } from '@xcelljs/core';

/**
 * A sheet's protection as ExcelJS holds it (`ws.sheetProtection`): the
 * `<sheetProtection>` attributes, read as "may this still be done". Only
 * what differs from the file's own default is there, so a freshly
 * protected sheet is `{ sheet: true }` and nothing more (4.4.0 measured,
 * 2026-12-07).
 */
export interface CompatSheetProtection {
  sheet?: boolean;
  objects?: boolean;
  scenarios?: boolean;
  selectLockedCells?: boolean;
  selectUnlockedCells?: boolean;
  formatCells?: boolean;
  formatColumns?: boolean;
  formatRows?: boolean;
  insertColumns?: boolean;
  insertRows?: boolean;
  insertHyperlinks?: boolean;
  deleteColumns?: boolean;
  deleteRows?: boolean;
  sort?: boolean;
  autoFilter?: boolean;
  pivotTables?: boolean;
  algorithmName?: string;
  hashValue?: string;
  saltValue?: string;
  spinCount?: number;
}

/**
 * Each permission as ExcelJS spells it, the core's name for it, and
 * whether the file allows it when the attribute is absent. ExcelJS puts
 * a permission in its model only where it differs from that, and the
 * core's own defaults table says the same (`codec/protection.ts`).
 */
const PERMISSIONS: readonly [
  keyof CompatSheetProtection,
  keyof SheetPermissions,
  boolean,
][] = [
  ['objects', 'editObjects', true],
  ['scenarios', 'editScenarios', true],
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
];

/** The hash fields, and which part of a recorded password each is. */
const HASHED: readonly [keyof CompatSheetProtection, keyof RecordedPassword][] =
  [
    ['algorithmName', 'algorithm'],
    ['hashValue', 'hash'],
    ['saltValue', 'salt'],
    ['spinCount', 'spinCount'],
  ];

const NAMES: readonly string[] = [
  'sheet',
  ...PERMISSIONS.map(([name]) => name),
  ...HASHED.map(([name]) => name),
];

/** No password at all, for a field of one to be set on, as ExcelJS allows. */
const NO_PASSWORD: RecordedPassword = {
  algorithm: undefined,
  hash: undefined,
  salt: undefined,
  spinCount: undefined,
};

/**
 * The sheet's protection as ExcelJS's model, or nothing when the sheet
 * is not protected.
 */
export function protectionOf(
  held: SheetProtection | undefined,
): CompatSheetProtection | undefined {
  if (held === undefined) return undefined;
  const model: CompatSheetProtection = { sheet: true };
  for (const [name, key, byDefault] of PERMISSIONS)
    if (held[key] !== byDefault) (model[name] as boolean) = held[key];
  const recorded = held.recordedPassword;
  if (recorded !== undefined)
    for (const [name, part] of HASHED)
      (model[name] as RecordedPassword[typeof part]) = recorded[part];
  return model;
}

/**
 * A handle on a sheet's protection, as ExcelJS hands over its model:
 * `ws.sheetProtection.formatCells = true` reaches the file, and what the
 * sheet does not say is not there at all.
 */
export class SheetProtectionHandle {
  /**
   * The sheet and the guard are held in private fields, which no
   * spread or `JSON.stringify` of the handle can see: ExcelJS hands
   * over a plain model, and code serialises it.
   */
  readonly #core: CoreWorksheet;

  readonly #beforeWrite: () => void;

  /** @internal */
  constructor(core: CoreWorksheet, beforeWrite: () => void) {
    this.#core = core;
    this.#beforeWrite = beforeWrite;
    define(this, 'sheet', {
      get: () => (this.#core.protection === undefined ? undefined : true),
      set: (value: unknown) => {
        this.#beforeWrite();
        if (value === true) this.#core.protect(this.permissions());
        else this.#core.unprotect();
      },
    });
    for (const [name, key, byDefault] of PERMISSIONS)
      define(this, name, {
        get: () => {
          const held = this.#core.protection?.[key];
          return held === byDefault ? undefined : held;
        },
        set: (value: unknown) => {
          if (typeof value !== 'boolean')
            throw new XcellError(`${name} must be true or false`);
          this.#beforeWrite();
          this.#core.protect({ ...this.permissions(), [key]: value });
        },
      });
    for (const [name, part] of HASHED)
      define(this, name, {
        get: () => this.#core.protection?.recordedPassword?.[part],
        set: (value: unknown) => {
          const recorded = {
            ...(this.#core.protection?.recordedPassword ?? NO_PASSWORD),
            [part]: value,
          };
          this.#beforeWrite();
          this.#core.protect({
            ...this.permissions(),
            recordedPassword: recorded,
          });
        },
      });
  }

  /**
   * Puts one field back to what the file says by saying nothing, which
   * is what deleting it from ExcelJS's model does: its writer leaves
   * out what the model does not hold.
   */
  drop(name: string): void {
    const permission = PERMISSIONS.find(([key]) => key === name);
    if (permission !== undefined) {
      this.#beforeWrite();
      this.#core.protect({
        ...this.permissions(),
        [permission[1]]: permission[2],
      });
      return;
    }
    const hashed = HASHED.find(([key]) => key === name);
    if (hashed !== undefined) {
      const held = this.#core.protection?.recordedPassword;
      // No recorded password means there is no field of one to take
      // away — and writing one back would throw away what the sheet
      // does hold, such as Excel's old 16-bit `password`.
      if (held === undefined) return;
      this.#beforeWrite();
      this.#core.protect({
        ...this.permissions(),
        recordedPassword: { ...held, [hashed[1]]: undefined },
      });
      return;
    }
    // `sheet` is the protection itself; anything else was never there.
    if (name === 'sheet') {
      this.#beforeWrite();
      this.#core.unprotect();
    }
  }

  /**
   * What the sheet allows now, to write back with one field changed —
   * or, where it is not protected, what the file allows by saying
   * nothing. The core's own defaults are Excel's Protect Sheet
   * checkboxes, which lock shapes and scenarios; ExcelJS's model says
   * nothing about those until it is told to.
   */
  private permissions(): Partial<SheetPermissions> {
    const held = this.#core.protection;
    return Object.fromEntries(
      PERMISSIONS.map(([, key, byDefault]) => [key, held?.[key] ?? byDefault]),
    ) as Partial<SheetPermissions>;
  }
}

/**
 * The handle a sheet hands over: a proxy, so that deleting a field
 * reaches the file. ExcelJS's model is a plain object, and `delete
 * ws.sheetProtection.formatRows` is how its writer is told to leave the
 * attribute out.
 */
export function handleFor(
  core: CoreWorksheet,
  beforeWrite: () => void,
): SheetProtectionHandle {
  const handle = new SheetProtectionHandle(core, beforeWrite);
  return new Proxy(handle, {
    deleteProperty(target, name) {
      if (typeof name === 'string') target.drop(name);
      return true;
    },
  });
}

/**
 * Makes `value` the sheet's protection, as assigning ExcelJS's model
 * does: what it does not say goes back to the file's default, the
 * password with it. The model the sheet just gave, put straight back,
 * changes nothing — so a password the model cannot hold (Excel's old
 * 16-bit one) is not thrown away by reading and writing.
 */
export function writeProtection(core: CoreWorksheet, value: unknown): void {
  if (value === null || value === undefined) {
    core.unprotect();
    return;
  }
  if (typeof value !== 'object')
    throw new XcellError('a sheet’s protection must be an object');
  const model = value as Record<string, unknown>;
  for (const name of Object.keys(model))
    if (!NAMES.includes(name))
      throw new XcellError(`a sheet’s protection has no \`${name}\``);
  if (model.sheet !== true) {
    core.unprotect();
    return;
  }
  const permissions: Record<string, boolean> = {};
  for (const [name, key, byDefault] of PERMISSIONS) {
    const given = model[name];
    if (given !== undefined && typeof given !== 'boolean')
      throw new XcellError(`${name} must be true or false`);
    permissions[key] = given === undefined ? byDefault : given;
  }
  const hashed = HASHED.some(([name]) => model[name] !== undefined);
  const recorded = hashed
    ? ({
        algorithm: text(model.algorithmName, 'algorithmName'),
        hash: text(model.hashValue, 'hashValue'),
        salt: text(model.saltValue, 'saltValue'),
        spinCount: model.spinCount as number | undefined,
      } satisfies RecordedPassword)
    : undefined;
  // Already what the sheet says: writing it again would clear what the
  // model cannot hold, and the file would say less than it did.
  if (same(protectionOf(core.protection), model)) return;
  core.protect({
    ...(permissions as unknown as SheetPermissions),
    // No hash in the model means no password, as ExcelJS's writer reads
    // it; `''` is how the core says "take the recorded one away".
    ...(recorded === undefined
      ? { password: '' }
      : { recordedPassword: recorded }),
  });
}

/** A hash field's text, or nothing where the model leaves it out. */
function text(value: unknown, name: string): string | undefined {
  if (value === undefined) return undefined;
  if (typeof value !== 'string')
    throw new XcellError(`${name} must be a string`);
  return value;
}

/** Whether a model says exactly what the sheet says. */
function same(
  held: CompatSheetProtection | undefined,
  model: Record<string, unknown>,
): boolean {
  if (held === undefined) return false;
  for (const name of NAMES)
    if ((held as Record<string, unknown>)[name] !== model[name]) return false;
  return true;
}

interface Accessors {
  get(): unknown;
  set(value: never): void;
}

/**
 * Puts the fields on the handle itself rather than on its prototype, so
 * that `{...ws.sheetProtection}` and `Object.keys` see them — ExcelJS
 * hands over a plain object, and code reads it like one.
 */
function define(target: object, name: string, accessors: Accessors): void {
  Object.defineProperty(target, name, {
    ...accessors,
    enumerable: true,
    configurable: true,
  });
}
