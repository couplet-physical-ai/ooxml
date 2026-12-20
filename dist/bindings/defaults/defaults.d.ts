/**
 * The colour names Word and Excel share; Visio maps them onto its own. A product ignores names it
 * does not use, so product-only names (Excel's `gridLine`) may be given as well.
 */
export interface OfficeThemeColors {
    background?: string | undefined;
    foreground?: string | undefined;
    card?: string | undefined;
    cardForeground?: string | undefined;
    popover?: string | undefined;
    popoverForeground?: string | undefined;
    primary?: string | undefined;
    primaryForeground?: string | undefined;
    primaryInk?: string | undefined;
    secondary?: string | undefined;
    secondaryForeground?: string | undefined;
    muted?: string | undefined;
    mutedForeground?: string | undefined;
    accent?: string | undefined;
    accentForeground?: string | undefined;
    destructive?: string | undefined;
    destructiveForeground?: string | undefined;
    border?: string | undefined;
    input?: string | undefined;
    ring?: string | undefined;
    radius?: string | undefined;
    [name: string]: string | undefined;
}
export interface OfficeDefaults {
    /** `auto` follows the page. */
    readonly theme?: 'light' | 'dark' | 'auto' | undefined;
    /** Merged colour by colour with an outer provider's. */
    readonly themeColors?: OfficeThemeColors | undefined;
    /** A BCP 47 tag (`de`, `zh-CN`). */
    readonly locale?: string | undefined;
}
/** What every hook returns without a provider. */
export declare const NO_DEFAULTS: OfficeDefaults;
/** The key the Vue and Svelte contexts use, the same in every copy of this package. */
export declare const OFFICE_DEFAULTS_KEY: unique symbol;
/** `own` over `outer`: a value that is undefined is inherited, and colours merge one by one. */
export declare function mergeDefaults(outer: OfficeDefaults, own: OfficeDefaults): OfficeDefaults;
/**
 * `mergeDefaults` that returns the previous object while nothing changed by value, so an inline
 * `themeColors={{ ... }}` does not re-render or re-colour every editor below. One per provider.
 */
export declare function createDefaultsMerger(): typeof mergeDefaults;
/** How one prop of a product takes a default. */
export interface DefaultRule {
    readonly from: keyof OfficeDefaults;
    /**
     * Passed when there is a provider but neither it nor the host gives a value, so a default that
     * is removed goes away in the editor too.
     */
    readonly rest?: unknown;
    /** Translates the shared value to the product's (Visio's colour names). Must be pure. */
    readonly map?: (value: any) => unknown;
}
/** Prop name to rule. */
export type DefaultRules = Readonly<Record<string, DefaultRule>>;
/** Word and Excel, whose props carry the shared names and values. */
export declare const OFFICE_DEFAULT_RULES: DefaultRules;
/** `props` with the provider's values for the props the host left undefined. */
export declare function resolveDefaults<P extends object>(props: P, defaults: OfficeDefaults, rules?: DefaultRules): P;
/**
 * `resolveDefaults` for a props object a framework tracks by reading it (Vue, Solid): the same
 * object, where a prop the host left undefined reads the provider's current value.
 */
export declare function liveDefaults<P extends object>(props: P, defaults: () => OfficeDefaults, rules?: DefaultRules): P;
/**
 * One object per framework copy for the whole page: the context a framework's `create` makes, found
 * again by every copy of this package (products built apart may each bring one), so one provider
 * serves them all. `owner` is the framework's own function, so two frameworks or versions on one
 * page never share a context.
 */
export declare function sharedContext<T>(owner: object, create: () => T): T;
