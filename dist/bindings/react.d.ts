import { type ForwardRefExoticComponent, type PropsWithoutRef, type RefAttributes, type RefObject } from 'react';
import type { MountedBinding } from './contract.js';
import { type ControllerContract } from './controller.js';
import type { DeferredHandleOptions, HandleSpec } from './handle.js';
export interface ReactBindingConfig<Props, O, B, H, E = unknown, S = unknown> {
    displayName: string;
    /** The members the component's `ref` exposes. */
    handle: HandleSpec<H>;
    handleOptions?: DeferredHandleOptions;
    /** Creates the element inside `host`; the binding it returns also serves the handle. */
    mount(host: HTMLDivElement, options: O): B;
    /** The mount options for a render's props; default the props themselves. */
    options?: (props: Props) => O;
    /** Attributes of the host `<div>`; default `{ className: props.className }`. */
    host?: (props: Props) => Record<string, unknown>;
    /** The contract's `state` (for `useBindingState`) and `lifecycle` (`onReady: 'mount'`). */
    contract?: ControllerContract<E, S>;
    /** The element the state follows; default the binding's `element` member. */
    element?: (binding: B) => E;
}
/**
 * A `forwardRef` component that mounts once, forwards every render's props through
 * `binding.update` (the binding itself skips unchanged values) and exposes a handle that throws a
 * clear error before mount. The handle also carries the state store `useBindingState` reads.
 */
export declare function createReactBinding<Props extends object, H, O = Props, B extends MountedBinding<O> = MountedBinding<O>, E = unknown, S = unknown>(config: ReactBindingConfig<Props, O, B, H, E, S>): ForwardRefExoticComponent<PropsWithoutRef<Props> & RefAttributes<H>>;
/**
 * The element's state snapshot through a component's ref (`useSyncExternalStore`): `null` before
 * mount and after unmount, the same object while nothing changed. Products re-export it typed:
 * `export const useWordState = (ref) => useBindingState<WordState>(ref)`.
 */
export declare function useBindingState<S>(ref: RefObject<unknown>): S | null;
