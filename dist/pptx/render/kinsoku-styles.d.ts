/**
 * Compute CSS properties for East Asian (kinsoku) line-breaking rules.
 *
 * These properties enforce CJK typographic rules based on OOXML paragraph
 * properties `eaLineBreak` and `latinLineBreak`. (`hangingPunctuation`, and
 * the kinsoku-off half of `eaLineBreak`, are run-text pieces built by
 * `text-east-asian-breaks`, not CSS.)
 * Returns a plain CSS style map (binding-agnostic); each binding maps the
 * keys onto its own style binding.
 */
import type { TextStyle } from 'ooxml-core/pptx';
/** A plain CSS style map (keys are CSS properties; binding-agnostic). */
export type KinsokuStyle = Record<string, string | number>;
/**
 * Compute the kinsoku line-break CSS style map for a TextStyle.
 *
 * @param textStyle - The TextStyle containing paragraph-level flags.
 * @returns A style map with line-breaking rules (empty when no style given).
 */
export declare function getKinsokuLineBreakStyles(textStyle: TextStyle | undefined): KinsokuStyle;
//# sourceMappingURL=kinsoku-styles.d.ts.map