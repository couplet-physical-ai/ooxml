import type { Equality } from './equality.js';
import type { HandleSpec } from './handle.js';
import { type LifecycleMap } from './lifecycle.js';
import type { StateSpec } from './state.js';
/** How `bindElement` forwards one prop to the element. */
export type ForwardPolicy = 
/** Written on every update: settings the user cannot change inside the element. */
'always'
/** Written the first time and then only when the prop changed since it was last written. */
 | 'changed'
/**
 * Like `changed`, but an undefined prop is skipped and not remembered, so the element keeps
 * what the user chose (File > Open renames the document; a later re-render must not undo it).
 */
 | 'defined'
/** Not forwarded by the kit: the product's mount function owns it (ordering, supersession). */
 | 'manual';
export interface PropRule<E = never, V = unknown> {
    readonly forward: ForwardPolicy;
    /** Compared and written in place of an undefined prop. */
    readonly fallback?: V;
    /** Default `Object.is`. */
    readonly same?: Equality<V>;
    /** Counts as already written at mount, so an equal first value is not written. */
    readonly initial?: V;
    /** Writes the value; default `element[key] = value`. */
    readonly apply?: (element: E, value: V) => void;
}
/**
 * Two-way binding of an event to a prop (`v-model:readOnly`, Angular `[(readOnly)]`): the adapter
 * emits `value(...args)` back to the prop when it differs from the prop's current value.
 */
export interface EventModel {
    readonly prop: string;
    readonly value: (...args: never[]) => unknown;
}
export interface EventRule<O extends string = string> {
    /** The handler option the event calls (`onDocumentChange`). */
    readonly option: O;
    /** The handler's arguments; default the event's `detail` alone. */
    readonly args?: (event: CustomEvent) => readonly unknown[];
    readonly model?: EventModel;
}
/** Argument shapes shared by the products' events. */
export declare const eventArgs: {
    /** The unwrapped detail (the default). */
    readonly detail: (event: CustomEvent) => readonly unknown[];
    /** The event itself, for cancelable events (`file-command`: call `preventDefault()`). */
    readonly event: (event: CustomEvent) => readonly unknown[];
    /** `(detail, event)`: the detail, plus the event to cancel (`teams-open-file`). */
    readonly detailAndEvent: (event: CustomEvent) => readonly unknown[];
    /** `(readOnly, detail)` for `readonly-change`. */
    readonly readOnly: (event: CustomEvent<{
        readOnly: boolean;
    }>) => readonly unknown[];
    /** One field of the detail (`dirty-change` carries `{ dirty }`). */
    readonly field: (name: string) => (event: CustomEvent) => readonly unknown[];
};
/**
 * `readonly-change` with `v-model:readOnly`: the model mirrors the host's own switch
 * (`detail.hostReadOnly`), never a collaboration role lock.
 */
export declare const readOnlyChange: EventRule<'onReadOnlyChange'>;
/**
 * The contract of one product binding. `props` lists every forwarded prop in forwarding order,
 * `events` maps each element event to its handler option, `handle` lists the handle members.
 * `state` (optional) is the element's reactive snapshot behind each framework's state hook, and
 * `lifecycle` (optional) maps the standard callbacks (`onLoad`, `onDirtyChange`...) onto events.
 */
export interface BindingContract<E = never, P extends object = Record<string, unknown>, H = unknown, N extends string = string, O extends string = string, S = unknown> {
    readonly props: {
        readonly [K in keyof P]-?: PropRule<E, P[K]>;
    };
    readonly events: {
        readonly [K in N]: EventRule<O>;
    };
    readonly handle: HandleSpec<H>;
    readonly state?: StateSpec<E, S>;
    readonly lifecycle?: LifecycleMap;
}
/** What every product's mount function returns: options in, teardown out. */
export interface MountedBinding<O> {
    update(options: O): void;
    destroy(): void;
}
/** Any contract, for the functions that only read its names. */
export interface AnyContract {
    readonly props: object;
    readonly events: Readonly<Record<string, EventRule>>;
    readonly handle: object;
    readonly lifecycle?: LifecycleMap;
}
export declare function eventNames(contract: Pick<AnyContract, 'events'>): string[];
/**
 * The handler option names (`onDocumentChange`), in event order, then the standard lifecycle
 * slots the contract maps and its events do not already name.
 */
export declare function optionNames(contract: Pick<AnyContract, 'events'>): string[];
/** Svelte callback props are the lower-case option: `onDocumentChange` is `ondocumentchange`. */
export declare const svelteHandlerName: (option: string) => string;
/** Angular outputs drop the `on`: `onDocumentChange` is `documentChange`. */
export declare const angularOutputName: (option: string) => string;
/** Maps handlers keyed by event name onto the contract's handler options. */
export declare function eventOptions<O extends object>(contract: Pick<AnyContract, 'events'>, handlers: object): O;
/**
 * Reads the handler options out of a framework's props, where each one is named `nameOf(option)`
 * (identity for React and Solid, `svelteHandlerName` for Svelte). `extra` adds options that are
 * not element events (`onReady`).
 */
export declare function handlerOptions<O extends object>(contract: Pick<AnyContract, 'events'>, source: object, nameOf?: (option: string) => string, extra?: readonly string[]): O;
/** Props plus handler options: what a product's mount function takes. */
export declare function contractOptions<O extends object>(contract: Pick<AnyContract, 'props' | 'events'>, source: object, nameOf?: (option: string) => string, extra?: readonly string[]): O;
/**
 * Handler options that emit an Angular component's outputs: each option emits the output named
 * `angularOutputName(option)` with the handler's first argument. A modelled event emits only its
 * model (`readOnlyChange` with the host's switch) and only when the input differs. `overrides`
 * replaces individual options (an output that carries two values).
 */
export declare function angularOutputs<O extends object>(contract: Pick<AnyContract, 'events'>, component: object, extra?: readonly string[], overrides?: Partial<O>): O;
