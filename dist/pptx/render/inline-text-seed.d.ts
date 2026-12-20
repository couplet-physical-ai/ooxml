/**
 * Seed and style the runs of a DOM inline text editor (vanilla, Svelte) so the
 * text keeps the face, size and spacing view mode painted it in.
 *
 * Those editors used to seed bare text (or unstyled spans) and set the body's
 * RAW `fontFamily` on the surface, overriding the block style. The raw name has
 * no substitution chain, so when the deck font was not painted (a webfont still
 * downloading, offline, or the download option off) view mode fell back to the
 * chain's stand-in while the editor fell back to the browser default serif:
 * the font visibly changed on double-click. Each run now carries the same
 * {@link segmentStyleToCss} style view mode and the list editor use, inside the
 * body's inherited font (substituted, autofit-scaled).
 *
 * @module render/inline-text-seed
 */
import type { TextSegment, TextStyle } from 'ooxml-core/pptx';
import type { RunFontSpec } from './text-metric-tracking.js';
/** Write `segment`'s view-mode run style onto `span` (body font inherited, autofit applied). */
export declare function applyInlineRunStyle(span: HTMLElement, segment: TextSegment, textStyle: TextStyle | undefined): RunFontSpec;
/**
 * Seed a plain (non-list) inline editor with `segments`, one styled span per
 * run inside a single text-flow container, or with `initialText` when the
 * element has no segments. Returns the element that holds the text.
 */
export declare function seedPlainInlineText(surface: HTMLElement, segments: readonly TextSegment[] | undefined, initialText: string, textStyle?: TextStyle): HTMLElement;
//# sourceMappingURL=inline-text-seed.d.ts.map