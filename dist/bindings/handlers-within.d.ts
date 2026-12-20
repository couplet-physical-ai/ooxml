/** Runs `call` and returns its result (Svelte's `untrack`). */
export type CallWithin = <T>(call: () => T) => T;
/**
 * Returns a function that copies options with each handler wrapped in `within`; arguments and the
 * result pass through. One callback keeps one wrapper, so comparing options by identity still works.
 * `isHandler` picks other names (Visio's `events` map is keyed by event).
 */
export declare function handlersWithin(within: CallWithin): <O extends object>(options: O, isHandler?: (name: string) => boolean) => O;
