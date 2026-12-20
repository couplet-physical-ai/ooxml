/**
 * The decoration extras a run's own CSS does not cover on its own: what a
 * NESTED span inside it must repeat, and the underline-style / double-strike
 * variant CSS layered on top of the boolean `text-decoration`.
 *
 * Split out of `text-run-style` to keep that module focused and small.
 */
import type { TextSegment } from 'ooxml-core/pptx';
import type { RunStyle } from './text-run-style.js';
/**
 * The decoration properties a NESTED span inside a run has to repeat.
 *
 * `text-decoration-line` and its colour / style / thickness companions do not
 * inherit: an ancestor's underline is *drawn through* its inline descendants,
 * but each descendant still computes `none` of its own. Four bindings never
 * notice, because shared's per-word split (`splitStyledRun`) clones the whole
 * run style onto every piece, so the element that directly parents the text
 * carries the underline. React renders one span per run and nests its per-word
 * metric pieces and per-script font spans INSIDE it, so the text's own parent
 * declared no decoration and a hyperlink (underlined by PowerPoint's default,
 * see {@link segmentStyleToCss} in `text-run-style.ts`) reported
 * `text-decoration-line: none` where the other four reported `underline`.
 *
 * @returns The decoration subset to merge onto a nested span, or `undefined`
 *          when the run carries no decoration and the span needs nothing.
 */
export declare function nestedTextDecorationStyle(style: RunStyle): RunStyle | undefined;
/**
 * Layer the underline-style / double-strike *variant* decoration CSS
 * (`text-decoration-style` / `-thickness` / `text-underline-offset`) onto a run
 * style. Kept separate from `segmentStyleToCss` (in `text-run-style.ts`) so
 * that helper's contract (boolean `textDecoration` only) stays stable for its
 * other consumers; this is applied additively by `buildParagraphs` when
 * building each run, mirroring React's segment renderer
 * (`text-segment-render.tsx`), which applies `resolveUnderlineDecorationStyle`
 * over the boolean underline.
 */
export declare function applyUnderlineVariant(style: RunStyle, seg: TextSegment): void;
//# sourceMappingURL=text-run-decoration.d.ts.map