/**
 * viewer-store.ts: the framework-neutral, selectively-subscribable store the
 * viewer's shared state is built on.
 *
 * WHY: the viewer's state currently lives at the root of each binding, and the
 * root hands whole objects down to every child. One state change therefore
 * re-renders the entire editor, however small the change was - the topology
 * complaint in issue #145. A component cannot opt out, because there is nothing
 * finer than "the state" to subscribe to.
 *
 * This store is the missing seam. A consumer subscribes to a SELECTOR, and is
 * woken only when that selector's output actually changes. A ribbon control
 * that reads one option is then insulated from an unrelated option changing,
 * without every intermediate component having to be memoised correctly.
 *
 * It deliberately does NOT depend on a state library. The repo already had this
 * idiom in miniature (`createViewerOptionsStore` plus React's
 * `useSyncExternalStore`); this generalises it rather than introducing a
 * dependency that each of the five bindings would then have to adapt to. Every
 * binding can consume a `subscribe` + `getState` pair natively: React through
 * `useSyncExternalStore`, Vue through a `shallowRef`, Angular through a signal,
 * Svelte through `$state`, and Vanilla by calling it directly.
 *
 * Two guarantees the bindings rely on:
 *  - A `setState` that produces the SAME state identity notifies nobody, so the
 *    no-op-write guards in `state-equality.ts` compose with this.
 *  - `batch` coalesces any number of writes into a single notification, so a
 *    semantic operation ("apply this theme") is one render, not one per field.
 */
/** Compare two selector outputs. Defaults to `Object.is`. */
export type ViewerStoreEquality<T> = (a: T, b: T) => boolean;
export interface ViewerStore<S> {
    /** The current state. Treat as immutable. */
    getState(): S;
    /**
     * Replace the state, or derive it from the current one. A result identical
     * (by `Object.is`) to the current state is dropped without notifying.
     */
    setState(next: S | ((current: S) => S)): void;
    /** Subscribe to every change. Returns an unsubscribe function. */
    subscribe(listener: () => void): () => void;
    /**
     * Subscribe to one projection of the state. `listener` runs only when
     * `selector`'s output changes under `isEqual`, so an unrelated part of the
     * state moving costs this subscriber nothing.
     */
    subscribeSelector<T>(selector: (state: S) => T, listener: (value: T, previous: T) => void, isEqual?: ViewerStoreEquality<T>): () => void;
    /**
     * Run `write`, coalescing every `setState` it performs into ONE notification
     * at the end. Nested batches flush only when the outermost completes. If the
     * batch nets to no change, nothing is notified at all.
     */
    batch(write: () => void): void;
}
export declare function createViewerStore<S>(initial: S): ViewerStore<S>;
export interface ViewerCommandStore<S, C> extends ViewerStore<S> {
    /**
     * Apply one or more semantic commands. Several commands dispatched together
     * are reduced in order and land as a SINGLE notification, so an operation
     * that touches three fields is one render rather than three.
     */
    dispatch(...commands: C[]): void;
}
/**
 * A {@link ViewerStore} driven by semantic commands rather than raw state
 * replacement, so call sites read as intent ("insert slide", "set blackout")
 * and the transition rules live in one reducer instead of being spread across
 * five bindings' event handlers.
 */
export declare function createViewerCommandStore<S, C>(initial: S, reduce: (state: S, command: C) => S): ViewerCommandStore<S, C>;
//# sourceMappingURL=viewer-store.d.ts.map