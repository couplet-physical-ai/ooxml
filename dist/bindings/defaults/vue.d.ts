import { type ComputedRef, type MaybeRefOrGetter, type PropType } from 'vue';
import { type DefaultRules, type OfficeDefaults, type OfficeThemeColors } from './defaults.js';
/**
 * Composable: theme, colours and locale for every Office component below the calling one. Pass a
 * ref or getter to change them live. What it leaves out comes from an outer provider.
 */
export declare function provideOfficeDefaults(defaults: MaybeRefOrGetter<OfficeDefaults>): void;
/** Composable: the defaults in effect here; an empty object without a provider. */
export declare function useOfficeDefaults(): ComputedRef<OfficeDefaults>;
/** `provideOfficeDefaults` as a component with a default slot and no element of its own. */
export declare const OfficeDefaultsProvider: import("vue").DefineComponent<import("vue").ExtractPropTypes<{
    theme: PropType<OfficeDefaults['theme']>;
    themeColors: PropType<OfficeThemeColors>;
    locale: StringConstructor;
}>, () => import("vue").VNode<import("vue").RendererNode, import("vue").RendererElement, {
    [key: string]: any;
}>[] | undefined, {}, {}, {}, import("vue").ComponentOptionsMixin, import("vue").ComponentOptionsMixin, {}, string, import("vue").PublicProps, Readonly<import("vue").ExtractPropTypes<{
    theme: PropType<OfficeDefaults['theme']>;
    themeColors: PropType<OfficeThemeColors>;
    locale: StringConstructor;
}>> & Readonly<{}>, {}, {}, {}, {}, string, import("vue").ComponentProvideOptions, true, {}, any>;
/**
 * `component` (a `defineVueBinding` result) taking the provider's value for each prop in `rules`
 * its host leaves out. The component stays one component: its template ref, emits and `v-model`
 * are unchanged.
 */
export declare function withOfficeDefaults<C extends object>(component: C, rules?: DefaultRules): C;
