/**
 * How one handle member behaves while nothing is mounted:
 * - `get`: a property; reading it throws (or gives `undefined` with `lenientGetters`).
 * - `call`: a method; calling it throws.
 * - `async`: a method returning a promise; calling it rejects.
 * - `optional-call`: a method that does nothing (`markClean` before mount is harmless).
 * - `{ fallback }`: a property that reads `fallback` (`dirty` is `false`). While mounted it reads
 *   the binding's live value on every access, so it is safe for state such as `dirty`.
 */
export type HandleMember = 'get' | 'call' | 'async' | 'optional-call' | {
    readonly fallback: unknown;
};
/** One entry per member of the handle `H`; a missing member is a compile error. */
export type HandleSpec<H> = {
    readonly [K in keyof H]-?: HandleMember;
};
export interface DeferredHandleOptions {
    /** The error thrown before mount and after unmount. Default `Editor is not mounted`. */
    readonly message?: string;
    /** `get` members read `undefined` instead of throwing (Vue templates read refs before mount). */
    readonly lenientGetters?: boolean;
}
/** The member names of a handle spec, in declaration order. */
export declare function handleKeys<H>(spec: HandleSpec<H>): (keyof H & string)[];
/**
 * A handle for adapters whose binding may not be mounted yet: every member reads the current
 * binding, so one handle object serves the whole lifetime of the component.
 */
export declare function deferredHandle<H>(spec: HandleSpec<H>, current: () => H | null | undefined, options?: DeferredHandleOptions): H;
/**
 * Defines the handle members on a class prototype (an Angular component), reading the binding of
 * each instance through `current`. Declare the members on the class with an interface merge.
 */
export declare function installHandle<H, T>(prototype: T, spec: HandleSpec<H>, current: (self: T) => H | null | undefined, options?: DeferredHandleOptions): void;
