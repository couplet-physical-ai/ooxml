/**
 * Build a slide element's rich text into rendered paragraphs of styled runs,
 * enriched with bullet markers + hanging-indent layout (framework-agnostic).
 *
 * THE paragraph builder: all five bindings call this and render the descriptor
 * it returns. It groups `textSegments` into paragraphs, resolves each
 * paragraph's bullet glyph / auto-number / font / colour, its marginLeft and
 * text-indent, its spacing, alignment and line-break rules, and drops the
 * core-inserted bullet-marker segment from the runs (the marker is rendered
 * separately so it can pick up bullet font/size/colour). Each binding maps the
 * returned plain-object styles onto its own style binding.
 *
 * It used to be described here as "mirrors React's `renderTextSegments`", which
 * was the problem rather than the design: React kept a private copy that had
 * drifted (it split paragraphs on a soft `a:br`, and never indented an
 * outline-level paragraph that authored no explicit `marL`). That copy is gone;
 * React's `text-paragraph-render` is now a view layer over this descriptor.
 */
import type { PptxElement, TextSegment, TextStyle } from 'ooxml-core/pptx';
import type { RenderParagraph } from './paragraph-types.js';
import type { FieldSubstitutionContext } from './text-field-substitution.js';
/**
 * The font a text body declares on its block (family with its substitution
 * chain, size in px), which a paragraph's strut inherits. The family carries
 * the body's PANOSE class like `buildTextBlockStyle` does, so a fixed-pitch
 * face that is missing gets the same monospace stand-in here as on the block.
 */
export declare function resolveBlockFont(textStyle: TextStyle | undefined, fontScale: number): {
    fontFamily: string;
    fontSizePx: number;
};
/**
 * Group `element`'s text segments into rendered paragraphs. Paragraph
 * separators are `isParagraphBreak` segments (post-edit remap) or bare `"\n"`
 * text segments (the slide-load path); soft line breaks insert a newline within
 * a paragraph. Bullets are suppressed for paragraphs with no visible text.
 *
 * When a `fieldContext` is supplied, any segment carrying a `fieldType`
 * (slide number, date/time, header/footer, slide title, docproperty) has its
 * run text replaced via {@link substituteFieldText}, matching React's
 * per-run substitution in `text-segment-render`. When omitted, the output is
 * byte-identical to the no-context path (substitution is a strict no-op).
 *
 * `segmentOverrides` replaces the element's own `textSegments` for this render
 * only. It exists for `a:linkedTxbx` chains, where the segments a box paints are
 * not its authored segments but the slice the chain's overflow distribution gave
 * it (see `getOverflowSegments`). It mirrors React's `renderTextSegments`
 * `segmentOverrides` argument, so all five bindings resolve a chain identically.
 * Everything downstream (autofit scale, paragraph indents, bullets) still comes
 * from the element, exactly as React does. Inline editors opt into preserving
 * trailing empty paragraphs because these are editable caret destinations;
 * static rendering keeps its established trailing-separator trimming policy.
 */
export declare function buildParagraphs(element: PptxElement, fieldContext?: FieldSubstitutionContext, segmentOverrides?: readonly TextSegment[], options?: {
    preserveTrailingEmpty?: boolean;
    /**
     * `false` leaves the `text-east-asian-breaks` pieces out of the runs, for
     * a caller that rebuilds them itself from `RenderParagraph.eastAsianBreaks`
     * (React, which re-joins each segment's pieces into one span).
     */
    eastAsianRunPieces?: boolean;
}): RenderParagraph[];
//# sourceMappingURL=text-paragraphs.d.ts.map