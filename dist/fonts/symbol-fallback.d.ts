import { SYMBOL_FALLBACK_FAMILY } from 'ooxml-core/text';
export { SYMBOL_FALLBACK_FAMILY };
/**
 * The bundled symbol face's `@font-face` rule (font data inline, about 100 KB), loaded once on
 * first use. A failed load (offline with a cold cache) is retried by the next call.
 */
export declare function loadSymbolFallbackCss(): Promise<string>;
/**
 * Settles once the face a page asked for (through {@link withSymbolFallback}) is among its
 * `<style>` rules, at once when none is pending. Exports that copy the page's rules wait for it.
 */
export declare function symbolFallbackSettled(): Promise<void>;
/**
 * Keep the authored face first; CSS selects this face only for missing glyphs. The face itself
 * joins the page when its data has loaded (the first call starts that); the browser then
 * repaints the text that names it.
 */
export declare function withSymbolFallback(family: string): string;
