/** Compares two values the way a prop forwarder does. */
export type Equality<T = unknown> = (a: T, b: T) => boolean;
/** Same items in the same order; `undefined` and `null` count as an empty list. */
export declare function sameList(a: readonly unknown[] | undefined | null, b: readonly unknown[] | undefined | null): boolean;
/**
 * Shallow, by value: an inline object (`themeColors`) passed on every render is not a change.
 * `undefined` and `null` count as an empty object.
 */
export declare function shallowEqual(a: object | undefined | null, b: object | undefined | null): boolean;
