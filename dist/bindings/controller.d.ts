import type { MountedBinding } from './contract.js';
import { type DeferredHandleOptions, type HandleSpec } from './handle.js';
import type { LifecycleMap } from './lifecycle.js';
import { type StateSpec, type StateStore } from './state.js';
/** The parts of a contract the controller reads: the reactive state and `onReady: 'mount'`. */
export interface ControllerContract<E, S> {
    readonly state?: StateSpec<E, S>;
    readonly lifecycle?: LifecycleMap;
}
export interface BindingControllerConfig<O, B, H, E = unknown, S = unknown> {
    handle: HandleSpec<H>;
    handleOptions?: DeferredHandleOptions;
    /** Creates the element inside `host`; the binding it returns also serves the handle. */
    mount(host: HTMLElement, options: O): B;
    /** Supplies `state` and `lifecycle`; without `state` the store's snapshot stays `null`. */
    contract?: ControllerContract<E, S>;
    /** The element the state follows; default the binding's `element` member. */
    element?: (binding: B) => E;
    /** Called with the binding after mount and `undefined` before teardown (a Vue `shallowRef`). */
    onBinding?: (binding: B | undefined) => void;
    /**
     * Where the handle reads the mounted binding; default the controller's own. A Vue factory
     * reads its `shallowRef` here so computeds over handle members follow mount and unmount.
     */
    current?: () => B | undefined;
}
export interface BindingController<O, B, H, S = unknown> {
    /** One handle for the controller's whole life; it carries the state store (`stateOf`). */
    readonly handle: H;
    /** The element's snapshot while mounted, `null` otherwise; subscribers survive remounts. */
    readonly state: StateStore<S>;
    /** The mounted binding, or `undefined`. */
    readonly binding: B | undefined;
    /** Mounts (tearing down a previous mount first) and calls `onReady(handle)` when declared. */
    mount(host: HTMLElement, options: O): B;
    /** Forwards options to the mounted binding; ignored while unmounted. */
    update(options: O): void;
    /** Unmounts; safe to call twice, and `mount` may run again (React StrictMode). */
    destroy(): void;
}
export declare function createBindingController<O, H, B extends MountedBinding<O> = MountedBinding<O>, E = unknown, S = unknown>(config: BindingControllerConfig<O, B, H, E, S>): BindingController<O, B, H, S>;
