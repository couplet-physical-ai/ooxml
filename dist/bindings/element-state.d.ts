import type { CallWithin } from './handlers-within.js';
import { type StateSpec, type StateStore } from './state.js';
export { handlersWithin, type CallWithin } from './handlers-within.js';
/** A Svelte store over a state store: `$state` in a component, `fromStore(...)` in runes. */
export interface ReadableState<S> {
    subscribe(run: (snapshot: S | null) => void): () => void;
}
/**
 * `within` wraps each delivery. A Svelte package passes `untrack`: an editor reports that it stopped
 * while Svelte removes its block, where a subscriber's write to `$state` is refused unless untracked.
 */
export declare function readableState<S>(store: StateStore<S>, within?: CallWithin): ReadableState<S>;
/**
 * A store that follows whatever handle `current()` returns now (a React ref, an Angular
 * `viewChild`): every call resolves the handle again, so it works before mount and across
 * remounts. Before mount the snapshot is `null` and subscribing is a no-op that the framework
 * repeats once the handle exists.
 */
export declare function handleState<S>(current: () => unknown): StateStore<S>;
/** Reactive state of one element, for code that already holds it (a Svelte action, vanilla). */
export interface ElementState<S> extends ReadableState<S> {
    /** The current snapshot (a getter; wrap it in `$state` or `fromStore` for runes). */
    readonly current: S | null;
    getSnapshot(): S | null;
    /** The plain store, for `useSyncExternalStore` or `followStore`. */
    readonly store: StateStore<S>;
    dispose(): void;
}
/** Follows `element` through `spec` until `dispose`. */
export declare function createElementState<E, S>(element: E, spec: StateSpec<E, S>): ElementState<S>;
