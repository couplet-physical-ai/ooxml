/**
 * Whether a matched pair is a text box whose WORDS were replaced without it
 * leaving its slot - the case PowerPoint dissolves in place rather than moving.
 *
 * @module render/morph-text-slot
 */
import type { PptxElement } from 'ooxml-core/pptx';
/**
 * A size-only text change that can fly as ONE copy, because one end of the
 * flight is entirely outside the top or left edge where the switch between
 * the two layouts cannot be seen. This avoids superimposing two layouts of the
 * same text during its flight. Restrict this to size-only run changes: a
 * change in wording, font, colour or emphasis still needs a cross-dissolve.
 *
 * Either end qualifies. Issue #141's slides 17 -> 18 bring a parked paragraph
 * IN from off the left edge; played backwards (18 -> 17) the same paragraph
 * flies OUT to that parking spot, and checking only the source left the
 * reverse cross-dissolving two layouts across the slide.
 *
 * @see morphOffstageTextAdoptsTarget for which layout the single copy paints.
 */
export declare function morphOffstageTextSizeChange(from: PptxElement, to: PptxElement): boolean;
/**
 * Whether the single travelling copy of {@link morphOffstageTextSizeChange}
 * paints the DESTINATION layout: only when the source is the off-stage end,
 * so the switch happens before the text enters. When the destination is the
 * off-stage end the copy keeps its own layout until it has left the slide.
 */
export declare function morphOffstageTextAdoptsTarget(from: PptxElement, to: PptxElement): boolean;
/**
 * Whether a matched pair of TEXT BOXES holds different wording in the same slot.
 *
 * Such a pair is animated as a pure dissolve: no translation, no scale, each
 * half painted at its own geometry with complementary opacity. Everywhere else
 * a matched pair interpolates its whole box, which is right for a shape - but a
 * text box's box is a container that PowerPoint re-fits around whatever it now
 * says, and its glyphs are laid out inside that box rather than scaled with it.
 * Interpolating it therefore stretches the wording by the amount the WORDS
 * changed length, which is never something PowerPoint shows.
 *
 * Measured on PowerPoint 16's own render (`CreateVideo`, 62.5fps):
 *
 *   - A text box whose wording changed while its box doubled in width dissolves
 *     glyph over glyph with the type at a constant size, still on its left
 *     margin: the box grew, the text did not.
 *   - The wheel deck's centre paragraphs (issue #160) re-fit by 11px and 12px
 *     between topic slides. Every frame of PowerPoint's transition is a blend of
 *     the two end states with a residual under 1.1/255, which no scaling or
 *     shifting of either half could produce.
 *   - A text box that genuinely MOVES (460px, wording changed too) travels the
 *     whole way while its glyphs cross-dissolve, so distance has to keep the
 *     interpolation. Hence the slot test rather than a blanket rule.
 *
 * @param fromElement - The outgoing half of the pair.
 * @param toElement - The incoming half.
 * @returns True when the pair should dissolve where it stands.
 */
export declare function morphTextReplacedInSlot(fromElement: PptxElement, toElement: PptxElement): boolean;
//# sourceMappingURL=morph-text-slot.d.ts.map