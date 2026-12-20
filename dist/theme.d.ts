import { type OfficeUiBlockKind, type OfficeUiProduct } from './building-block-styles.js';
export { BUILDING_BLOCKS_CSS, type OfficeUiBlockKind, type OfficeUiProduct, } from './building-block-styles.js';
export { LEGACY_OFFICE_THEME_TOKENS, legacyThemeAliases, legacyThemeBridge, shadcnBridge, themeBridge, type ShadcnBridgeOptions, type ThemeBridgeMap, } from './theme-bridge.js';
export { applyOfficeLook, CARDS_LOOK_CSS, CARDS_LOOK_PROPERTIES, normalizeOfficeLook, OFFICE_LOOK_ATTRIBUTE, OFFICE_LOOKS, type OfficeLook, } from './look.js';
export { LOOK_DARK_TOKENS, LOOK_TOKENS } from './look-tokens.js';
export { COMPACT, FOCUS_RING, isDerivedToken, OFFICE_TOKENS, tok, TOUCH, type OfficeToken, } from './tokens.js';
/**
 * Theme-token foundation. Custom properties cross shadow boundaries, so one `<style>` in the
 * document head themes every control. Every token also has a fallback inside each control, so
 * installing the theme is optional; a host overrides any token on `:root` or on a container.
 */
export declare const THEME_STYLE_ID = "office-ui-theme";
/**
 * Locally installed CJK UI faces per language, after the Latin ones. Han characters are shared by
 * Chinese, Japanese and Korean but drawn differently, so the faces are keyed on the host's `lang`
 * (a document or container attribute) instead of being appended to every stack. No web fonts.
 */
export declare const CJK_UI_FONTS: Readonly<Record<'ja' | 'ko' | 'zh-CN', string>>;
export declare const THEME_CSS: string;
/** Idempotent per document or shadow root. Browser-only; false without a style container. */
export declare function installOfficeUiTheme(root?: Document | ShadowRoot | undefined): boolean;
/** Install enclosing root rules now, then recheck after a native framework inserts a prepared host. */
export declare function installOfficeUiThemeFor(host: HTMLElement): boolean;
/** Marks only the library control's own root. Theme state and custom tokens stay on host scopes. */
export declare function prepareOfficeUiBlock(host: HTMLElement, kind: OfficeUiBlockKind, product?: OfficeUiProduct): void;
