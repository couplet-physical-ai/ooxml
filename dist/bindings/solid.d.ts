import { type Accessor } from 'solid-js';
import type { MountedBinding } from './contract.js';
import { type ControllerContract } from './controller.js';
import type { DeferredHandleOptions, HandleSpec } from './handle.js';
/** Inline style for the host, Solid's `style` prop shape: kebab-case properties. */
export type SolidHostStyle = Record<string, string | number | undefined>;
/** Host attributes beyond `class` that the component owns, on the server and in the browser. */
export interface SolidHostAttributes {
    style?: SolidHostStyle | undefined;
    /** Plain attributes such as `aria-label`; `undefined` leaves the attribute out. */
    attributes?: Record<string, string | undefined> | undefined;
}
export interface SolidBindingConfig<Props, O, B, H, E = unknown, S = unknown> {
    handle: HandleSpec<H>;
    handleOptions?: DeferredHandleOptions;
    mount(host: HTMLDivElement, options: O): B;
    /** The mount options; reading each prop here is what makes the effect track it. */
    options(props: Props): O;
    /** The callback prop that receives the handle once mounted. Default `editorRef`. */
    ref?: string;
    /** The contract's `state` (for `createBindingState`) and `lifecycle` (`onReady: 'mount'`). */
    contract?: ControllerContract<E, S>;
    /** The element the state follows; default the binding's `element` member. */
    element?: (binding: B) => E;
    /**
     * Host attributes read from the props: rendered (escaped) on the server and kept in step in
     * the browser, where a style property or attribute that is dropped is removed.
     */
    host?: (props: Props) => SolidHostAttributes;
}
export declare function createSolidBinding<Props extends {
    class?: string | undefined;
}, H, O, B extends MountedBinding<O> = MountedBinding<O>, E = unknown, S = unknown>(config: SolidBindingConfig<Props, O, B, H, E, S>): (props: Props) => HTMLDivElement;
/**
 * The element's state through a binding's handle, as a Solid accessor: `null` until the handle
 * arrives and after unmount. Call it in a component or root; the subscription ends with it.
 * Products re-export it typed: `createWordState = (handle) => createBindingState<WordState>(handle)`.
 */
export declare function createBindingState<S>(handle: Accessor<unknown>): Accessor<S | null>;
