/** `subscribe` / `getSnapshot` plus the target it follows: what every framework adapter drives. */
export interface FollowController<S> {
    subscribe(onChange: () => void): () => void;
    /** The same object until something changed. */
    getSnapshot(): S;
    /** Follows a handle, a component instance or an element; `null` follows nothing. */
    follow(target: unknown): void;
    /** Stops following. Safe to call twice, and `follow` may run again (React StrictMode). */
    release(): void;
}
/** The element `target` shows now; `undefined` before mount and after unmount. */
export declare function elementOf<E>(target: unknown): E | undefined;
export interface ElementFollower<E> {
    readonly element: E | undefined;
    follow(target: unknown): void;
}
/** Calls `changed` whenever the element behind the followed target appears, goes or is replaced. */
export declare function createElementFollower<E>(changed: (element: E | undefined) => void): ElementFollower<E>;
