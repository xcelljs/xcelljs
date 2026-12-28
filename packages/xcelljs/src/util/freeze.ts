/**
 * Freezes a value and everything in it, and gives it back. What is frozen
 * already is taken to be so all the way down, as everything is that this
 * or {@link owned} froze, so asking again costs one look.
 */
export function deepFreeze<T>(value: T): T {
  if (typeof value === 'object' && value !== null && !Object.isFrozen(value)) {
    for (const child of Object.values(value)) deepFreeze(child);
    Object.freeze(value);
  }
  return value;
}

/** The properties to take from an object, and those of the objects in them. */
export interface Shape {
  readonly [name: string]: true | Shape;
}

/** Whether what this property says can never change. */
function settled(value: object, name: string | number): boolean {
  const held = Object.getOwnPropertyDescriptor(value, name);
  return held === undefined || 'value' in held;
}

/**
 * A caller's object as one of our own: a frozen copy, so that nothing the
 * caller does later changes what was checked. Each property the shape names
 * is read once, by name, as the types promise it can be: a getter counts,
 * its class's too, and a name the shape does not hold is left behind.
 *
 * One that is frozen already, and says all of it in plain properties and
 * nothing else, is kept as it is: a value read from a cell and set again is.
 *
 * `read` holds what was read of it before, which is not read again.
 */
export function owned<T>(
  value: T,
  shape: Shape,
  read: Readonly<Record<string, unknown>> = {},
): T {
  if (typeof value !== 'object' || value === null) return value;
  const copy: Record<string, unknown> = {};
  let same =
    Object.isFrozen(value) &&
    Object.getPrototypeOf(value) === Object.prototype &&
    Reflect.ownKeys(value).every((name) => Object.hasOwn(shape, name));
  for (const [name, inner] of Object.entries(shape)) {
    const held = (Object.hasOwn(read, name) ? read : (value as typeof read))[
      name
    ];
    const kept = inner === true ? held : owned(held, inner);
    if (kept !== undefined) copy[name] = kept;
    same &&= kept === held && settled(value, name);
  }
  return same ? value : (Object.freeze(copy) as T);
}

/**
 * The same for a list, whose entries `take` checks and makes our own. It is
 * told of every place up to the length, so a hole anywhere is an
 * `undefined` for it to refuse.
 */
export function ownedList<T>(
  list: readonly T[],
  take: (entry: T, at: number) => T,
): readonly T[] {
  const copy: T[] = [];
  let same =
    Object.isFrozen(list) &&
    Object.getPrototypeOf(list) === Array.prototype &&
    // Its entries and `length`, and nothing else.
    Reflect.ownKeys(list).length === list.length + 1;
  for (let at = 0; at < list.length; at++) {
    const held = list[at]!;
    const kept = take(held, at);
    copy.push(kept);
    same &&= kept === held && settled(list, at);
  }
  return same ? list : Object.freeze(copy);
}
