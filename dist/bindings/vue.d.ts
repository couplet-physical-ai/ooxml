import { type ComponentObjectPropsOptions } from 'vue';
import { type AnyContract, type MountedBinding } from './contract.js';
import { type ControllerContract } from './controller.js';
import type { DeferredHandleOptions, HandleSpec } from './handle.js';
export { useBindingState } from './vue-state.js';
type Emit = (event: string, ...args: unknown[]) => void;
export interface VueBindingConfig<PO, O, B, H, E = unknown, S = unknown> {
    name: string;
    /** Vue's runtime prop declarations (types, Boolean casting, defaults). */
    props: PO;
    /** Generates the emits and the default mount options. */
    contract: Pick<AnyContract, 'props' | 'events'>;
    /** Options that are not element events, emitted under their own name (`{ ready: 'onReady' }`). */
    callbacks?: Readonly<Record<string, string>>;
    /** Replaces the generated emits. */
    emits?: readonly string[];
    handle: HandleSpec<H>;
    /** Default `{ lenientGetters: true }`: a template may read `element` before mount. */
    handleOptions?: DeferredHandleOptions;
    mount(host: HTMLElement, options: O): B;
    /** Replaces the generated mount options (props plus one emitting handler per event). */
    options?: (props: Record<string, unknown>, emit: Emit) => O;
    /** The contract's `state` (for `useBindingState`); default `contract` when it declares one. */
    state?: ControllerContract<E, S>;
    /** The element the state follows; default the binding's `element` member. */
    element?: (binding: B) => E;
}
/**
 * The emits a contract generates: every event, `update:<prop>` per model, the standard lifecycle
 * slots it maps (`dirtyChange`, `load`), then the callbacks.
 */
export declare function vueEmits(contract: Pick<AnyContract, 'events'>, callbacks?: Readonly<Record<string, string>>): string[];
/** Handler options that re-emit each event (and its model) from a Vue component. */
export declare function vueEmitters(contract: Pick<AnyContract, 'events'>, props: Record<string, unknown>, emit: Emit, callbacks?: Readonly<Record<string, string>>): Record<string, (...args: unknown[]) => void>;
export declare function defineVueBinding<PO extends ComponentObjectPropsOptions, H, O = Record<string, unknown>, B extends MountedBinding<O> = MountedBinding<O>, E = unknown, S = unknown>(config: VueBindingConfig<PO, O, B, H, E, S>): import("vue").DefineComponent<ComponentObjectPropsOptions<{
    [x: string]: unknown;
}> extends PO ? {} : import("vue").ExtractPropTypes<PO>, () => import("vue").VNode<import("vue").RendererNode, import("vue").RendererElement, {
    [key: string]: any;
}>, {}, {}, {}, import("vue").ComponentOptionsMixin, import("vue").ComponentOptionsMixin, string[], string, import("vue").PublicProps, Readonly<ComponentObjectPropsOptions<{
    [x: string]: unknown;
}> extends PO ? {} : import("vue").ExtractPropTypes<PO>> & Readonly<{
    [x: `on${Capitalize<string>}`]: ((...args: any[]) => any) | undefined;
}>, import("vue").ExtractDefaultPropTypes<PO>, {}, {}, {}, string, import("vue").ComponentProvideOptions, true, {}, any>;
