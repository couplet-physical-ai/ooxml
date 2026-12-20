/** How a binding reads its element's state, declared once in the product's contract. */
export interface StateSpec<E = never, S = unknown> {
    /** The current snapshot. Called after each invalidating event and on every `getSnapshot`. */
    read(element: E): S;
    /** Element events after which the snapshot may have changed (`dirty-change`, `zoom-change`). */
    readonly events?: readonly string[];
    /** Another change source (a controller's own `subscribe`); returns its unsubscribe. */
    subscribe?(element: E, onChange: () => void): () => void;
    /**
     * When two snapshots count as the same, so an unchanged state keeps its identity. Default
     * `shallowEqual` for objects and `Object.is` otherwise. A method, not a function property, so a
     * spec for a narrower element or state still passes where `StateSpec<unknown>` is expected.
     */
    same?(a: S, b: S): boolean;
}
/** `subscribe` / `getSnapshot`: the shape `useSyncExternalStore` takes. `null` while unmounted. */
export interface StateStore<S> {
    subscribe(onChange: () => void): () => void;
    getSnapshot(): S | null;
}
/** A store a binding owns for its whole life: subscribers survive mount, unmount and remount. */
export interface ElementStateStore<E, S> extends StateStore<S> {
    /** Follows `element` (replacing any previous one) and notifies when the snapshot changed. */
    attach(element: E): void;
    /** Stops following; the snapshot becomes `null`. */
    detach(): void;
}
/** Creates the store a component, controller or action keeps for one mounted element. */
export declare function createStateStore<E, S>(spec: StateSpec<E, S>): ElementStateStore<E, S>;
/**
 * Mirrors a store into a framework's own reactive cell (an Angular `signal`'s `set`, a Svelte
 * `$state` assignment, a Solid setter): writes the snapshot now and after every change. Returns
 * the unsubscribe.
 */
export declare function followStore<S>(store: StateStore<S>, set: (snapshot: S | null) => void): () => void;
/** The key under which a component's handle carries its state store (see `stateOf`). */
export declare const BINDING_STATE: unique symbol;
/** Puts `store` on a handle, not enumerable, so hooks given only the handle or a ref find it. */
export declare function attachState<H extends object, S>(handle: H, store: StateStore<S>): H;
/** The state store a binding's handle carries, or `undefined` (no `state` in the contract). */
export declare function stateOf<S>(handle: unknown): StateStore<S> | undefined;
