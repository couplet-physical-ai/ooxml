/**
 * Caption and colour helpers every chart Format pane section shares. Captions
 * carry `chartFormat.*` keys with English fallbacks; a product's translator
 * maps them onto its own dictionary (PowerPoint prefixes `pptx.`, Excel looks
 * the English text up).
 *
 * @module chart/format-pane-common
 */
import type { ChartFormatChoice, ChartFormatText } from './format-pane-types.js';
export declare const t: (key: string, fallback: string) => ChartFormatText;
export declare const choice: (value: string, key: string, fallback: string, extra?: Partial<ChartFormatChoice>) => ChartFormatChoice;
/** Percent 0..100 for display. */
export declare const pct: (value: number | undefined) => number;
/** `#RRGGBB` for an `<input type=color>`; unknown colours fall back to black. */
export declare function hexForInput(color: string | undefined, fallback?: string): string;
/**
 * A translator: the caption's key, its parameters and the English fallback. It returns the key
 * itself (or an empty string) when it has no translation, so the fallback is used.
 */
export type ChartFormatTranslate = (key: string, params?: Readonly<Record<string, string | number>>, fallback?: string) => string;
/** Resolves a caption with `tr`, filling `{{name}}` parameters in either result. */
export declare function translateChartFormatText(value: ChartFormatText, tr: ChartFormatTranslate): string;
