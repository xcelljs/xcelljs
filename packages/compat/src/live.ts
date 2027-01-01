/**
 * Values ExcelJS hands over as its own, so that changing a part of one
 * (`cell.font.bold = true`) changes the workbook. Compat reads a value out
 * of the core, which makes what it hands over a copy; a change made inside
 * that copy is taken to the place it was read from, as assigning the whole
 * value there would.
 */
import { XcellError } from '@xcelljs/core';

/** The place a value was read from. */
export interface Home<T> {
  /**
   * What the place holds, for telling whether it still holds what was
   * read: two of these are compared with `===`.
   */
  mark(): unknown;
  /**
   * Puts the whole value there, or throws and changes nothing. `was` is
   * the mark of what it takes the place of.
   */
  write(value: T, was: unknown): void;
  /** What to call it in a message: `the font of A1`. */
  name(): string;
}

/** Answers with the plain object a proxy stands for. */
const PLAIN = Symbol('plain');

/** Methods that change an array in several steps, taken as one change. */
const IN_ONE_STEP: ReadonlySet<PropertyKey> = new Set([
  'copyWithin',
  'fill',
  'pop',
  'push',
  'reverse',
  'shift',
  'sort',
  'splice',
  'unshift',
]);

/** A value handed over, and the traps that follow what is done to it. */
export class Live<T extends object> implements ProxyHandler<object> {
  /** What the caller is given. */
  readonly value: T;
  private readonly proxies = new Map<object, object>();
  private isCut = false;

  /**
   * @param plain the value, which nothing else holds
   * @param seen `home.mark()` as `plain` was read
   */
  constructor(
    private readonly plain: T,
    private readonly home: Home<T>,
    private seen: unknown,
  ) {
    this.value = this.wrap(plain) as T;
  }

  /** Whether the place still holds what was handed over. */
  stands(mark: unknown): boolean {
    return !this.isCut && mark === this.seen;
  }

  /**
   * Cuts the value off where something else is put in its place. It goes
   * on as an object of its own, as the one ExcelJS held before does. Being
   * put back where it came from leaves it there.
   */
  replacedBy(given: unknown): void {
    if (given !== this.value) this.isCut = true;
  }

  get(target: object, key: PropertyKey): unknown {
    if (key === PLAIN) return target;
    const held: unknown = Reflect.get(target, key);
    if (isPart(held)) return this.wrap(held);
    return Array.isArray(target) && IN_ONE_STEP.has(key)
      ? (...given: unknown[]) => this.step(target, key, given)
      : held;
  }

  set(target: object, key: PropertyKey, given: unknown): boolean {
    const value = plainCopy(given);
    return Object.hasOwn(target, key)
      ? Object.is(Reflect.get(target, key), value) ||
          this.defineProperty(target, key, { value })
      : this.defineProperty(target, key, {
          value,
          writable: true,
          enumerable: true,
          configurable: true,
        });
  }

  deleteProperty(target: object, key: PropertyKey): boolean {
    return (
      !Object.hasOwn(target, key) ||
      this.change(target, () => Reflect.deleteProperty(target, key))
    );
  }

  defineProperty(
    target: object,
    key: PropertyKey,
    to: PropertyDescriptor,
  ): boolean {
    return this.change(target, () => Reflect.defineProperty(target, key, to));
  }

  /** Runs one of an array's own methods, as one change. */
  private step(target: unknown[], key: PropertyKey, given: unknown[]): unknown {
    const method = Reflect.get(target, key) as (...all: unknown[]) => unknown;
    const gave = this.change(target, () =>
      method.apply(target, given.map(plainCopy)),
    );
    return gave === target ? this.wrap(target) : gave;
  }

  /** Makes a change, and takes it back where the place turns it down. */
  private change<R>(target: object, make: () => R): R {
    if (this.isCut || !holds(this.plain, target)) return make();
    if (this.home.mark() !== this.seen)
      throw new XcellError(
        `${this.home.name()} has changed since this object was read from it: read it again`,
      );
    const before = Object.getOwnPropertyDescriptors(target);
    const made = make();
    try {
      this.home.write(this.plain, this.seen);
    } catch (error) {
      for (const key of Reflect.ownKeys(target))
        if (!Object.hasOwn(before, key)) Reflect.deleteProperty(target, key);
      Object.defineProperties(target, before);
      throw error;
    }
    this.seen = this.home.mark();
    return made;
  }

  private wrap(target: object): object {
    let proxy = this.proxies.get(target);
    if (proxy === undefined) {
      proxy = new Proxy(target, this);
      this.proxies.set(target, proxy);
    }
    return proxy;
  }
}

/**
 * A place whose value is one object for as long as the place holds what
 * was read.
 */
export class Place<T extends object> {
  private held: Live<T> | undefined;

  constructor(private readonly home: Home<T>) {}

  /** What is there, as `read` gives it where it has to be read again. */
  give(read: () => unknown): T {
    if (this.held?.stands(this.home.mark())) return this.held.value;
    const plain = plainCopy(read()) as T;
    this.held = new Live<T>(plain, this.home, this.home.mark());
    return this.held.value;
  }

  /** Said once the place has been assigned. */
  assigned(given: unknown): void {
    this.held?.replacedBy(given);
  }
}

/** The same type with nothing read-only in it. */
export type Writable<T> = T extends Date
  ? T
  : T extends readonly (infer E)[]
    ? Writable<E>[]
    : T extends object
      ? { -readonly [K in keyof T]: Writable<T[K]> }
      : T;

/** Whether `part` is in the value still, and was not taken out of it. */
function holds(value: object, part: object): boolean {
  return (
    value === part ||
    Object.values(value).some((inner) => isPart(inner) && holds(inner, part))
  );
}

/** Whether this is followed inside a value: a plain object, or an array. */
function isPart(value: unknown): value is object {
  if (typeof value !== 'object' || value === null) return false;
  if (Array.isArray(value)) return true;
  const proto: unknown = Object.getPrototypeOf(value);
  return proto === Object.prototype || proto === null;
}

/**
 * A copy with nothing live in it. What is put into a value is not tied to
 * the object it came from, which may be a part of another cell's.
 */
export function plainCopy(value: unknown): unknown {
  if (!isPart(value)) return value;
  const from = (value as { [PLAIN]?: object })[PLAIN] ?? value;
  return Array.isArray(from)
    ? from.map(plainCopy)
    : Object.fromEntries(
        Object.entries(from).map(([key, inner]) => [key, plainCopy(inner)]),
      );
}
