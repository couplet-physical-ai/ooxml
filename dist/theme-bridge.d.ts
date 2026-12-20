import { type OfficeToken } from './tokens.js';
/** Legacy shadcn names share one semantic mapping across all product compatibility layers. */
export declare const LEGACY_OFFICE_THEME_TOKENS: {
    readonly background: '--office-background';
    readonly foreground: '--office-foreground';
    readonly card: '--office-surface';
    readonly 'card-foreground': '--office-foreground';
    readonly popover: '--office-popover';
    readonly 'popover-foreground': '--office-popover-foreground';
    readonly primary: '--office-accent';
    readonly 'primary-foreground': '--office-accent-foreground';
    readonly 'primary-ink': '--office-accent-ink';
    readonly secondary: '--office-surface';
    readonly 'secondary-foreground': '--office-foreground';
    readonly muted: '--office-surface';
    readonly 'muted-foreground': '--office-muted-foreground';
    readonly accent: '--office-selected';
    readonly 'accent-foreground': '--office-foreground';
    readonly destructive: '--office-danger';
    readonly 'destructive-foreground': '--office-danger-foreground';
    readonly border: '--office-border';
    readonly input: '--office-control-border';
    readonly ring: '--office-ring';
    readonly radius: '--office-radius';
    readonly font: '--office-font';
};
/**
 * Resolve on an outer host; bridge the computed aliases on inner chrome to avoid CSS cycles. The
 * accent ink follows the product's own primary when a host set only that, so a custom primary
 * keeps colouring its text; otherwise it is the inherited `--office-accent-ink`.
 */
export declare function legacyThemeAliases(selector: string, prefix: string, privatePrefix: string): string;
export declare function legacyThemeBridge(selector: string, privatePrefix: string): string;
/**
 * Feeds the `--office-*` tokens from a product's own theme, so the shared elements follow it.
 * Products (docx, xlsx, pptx, visio) already name their theme after shadcn/ui
 * (`--<prefix>foreground`, `--<prefix>muted-foreground`, ...); `shadcnBridge('--dve-')` is the
 * whole bridge for such a product. `themeBridge` takes any mapping for the rest.
 *
 * The CSS is declared on the selector you give (usually `:host` inside a shadow root, or the
 * product's root element), not on `:root`: a product's colours often resolve where they are read,
 * so a nested theme, a dark scheme or a host override keeps working. Pure strings, no DOM.
 */
export type ThemeBridgeMap = Partial<Record<OfficeToken, string>>;
/**
 * `selector { --office-x: value; ... }` for a mapping; entries without a value are skipped. Tokens
 * derived from a mapped one (`--office-select-background` from `--office-background`) need no
 * entry: the theme never declares them, so they resolve where they are read and follow the bridge.
 */
export declare function themeBridge(selector: string, map: ThemeBridgeMap): string;
export interface ShadcnBridgeOptions {
    /** Extra or overriding `--office-*` values, for example `{ '--office-font': '...' }`. */
    extra?: ThemeBridgeMap;
    /** A literal each theme variable falls back to when the product does not define it. */
    fallbacks?: Partial<Record<string, string>>;
}
/**
 * The bridge for a product whose theme variables are `<prefix><shadcn-name>`
 * (`prefix` includes the dashes, for example `'--dve-'` or `'--pptx-'`).
 */
export declare function shadcnBridge(selector: string, prefix: string, options?: ShadcnBridgeOptions): string;
