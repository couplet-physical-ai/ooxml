import type { BindingContract, EventRule } from './contract.js';
import { type LifecycleMap } from './lifecycle.js';
/** Stops some (or, without names, all) of the listeners `listenEvents` added. */
export type Unlisten = (names?: Iterable<string>) => void;
/**
 * Listens to every event in `events` on `element`; each one calls the handler option the rule
 * names, read through `handlers()` at event time, with the rule's arguments. `onEvent` runs first
 * (a product records what the element emitted, so it is not echoed back as a prop).
 */
export declare const listenEvents: (element: EventTarget, events: Readonly<Record<string, EventRule>>, handlers: () => object, onEvent?: (name: string, event: CustomEvent) => void) => Unlisten;
export interface BoundElement<P> {
    /** Forwards the props whose policy says so (every policy but `manual`). */
    update(next: {
        readonly [K in keyof P]?: P[K] | undefined;
    }): void;
    /** The value last written for `key`. */
    sent(key: keyof P & string): unknown;
    unlisten: Unlisten;
}
export interface BindElementOptions {
    onEvent?: (name: string, event: CustomEvent) => void;
}
/**
 * Listens to the standard lifecycle slots the contract maps (`onLoad`, `onDirtyChange`...) and
 * calls the handler option of the slot's name. Slots the contract's events already deliver under
 * the same option are skipped, so no callback runs twice.
 */
export declare const listenLifecycle: (element: EventTarget, contract: {
    readonly events: Readonly<Record<string, EventRule>>;
    readonly lifecycle?: LifecycleMap;
}, handlers: () => object) => Unlisten;
/**
 * Wires `element` to a product contract. `handlers()` returns the current handler options (the
 * latest props), read at event time. Product-specific steps (a document model that must follow
 * collaboration, `src` supersession) stay in the product's mount function around `update`.
 */
export declare function bindElement<E extends EventTarget, P extends object>(element: E, contract: Pick<BindingContract<E, P>, 'props' | 'events' | 'lifecycle'>, handlers: () => object, options?: BindElementOptions): BoundElement<P>;
/** Swaps the classes a binding added (`previous`) for `next`, leaving the element's own classes. */
export declare function syncClassName(element: Element, previous: string | undefined, next: string | undefined): void;
