/**
 * `text-run-ruby`: the phonetic guide (`a:ruby`, furigana / pinyin) as a
 * framework-neutral run field.
 *
 * Core has always parsed a ruby run in full (`rubyText`, `rubyAlignment`,
 * `rubyFontSize`, `rubyStyle`) and has always saved it back, but the annotation
 * was RENDERED in React alone: `buildParagraphs` never read `seg.rubyText`, so
 * the guide simply vanished in Vue, Angular, Svelte and Vanilla (the base text
 * still painted, which is why nothing looked broken).
 *
 * This module resolves the annotation into a `{ text, style }` descriptor that
 * rides the run, so each binding renders the same `<ruby>` / `<rt>` markup from
 * the same decision.
 *
 * @module render/text-run-ruby
 */
import type { TextSegment } from 'ooxml-core/pptx';
import type { RunFontSpec } from './text-metric-tracking.js';
import type { RunStyle } from './text-run-style.js';
/** A run's phonetic guide, ready to render as `<rt>` above the base text. */
export interface RunRuby {
    /** The annotation itself (`a:ruby/a:rt`), e.g. the furigana reading. */
    text: string;
    /** Inline style for the `<rt>` element (size, family, alignment, colour). */
    style: RunStyle;
}
/**
 * Resolve a segment's phonetic guide, or `undefined` when it carries none.
 *
 * @param segment    The authored segment (already field-substituted upstream).
 * @param baseFontSizePx The rendered size of the base text, in px.
 * @param blockFont  What a run inheriting no font of its own takes from the body.
 * @param baseColor  The base run's resolved colour, used when the annotation
 *                   declares none.
 * @returns The annotation and its `<rt>` style, or `undefined`.
 */
export declare function resolveRunRuby(segment: TextSegment, baseFontSizePx: number, blockFont: RunFontSpec, baseColor?: string): RunRuby | undefined;
//# sourceMappingURL=text-run-ruby.d.ts.map