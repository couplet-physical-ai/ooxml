/**
 * Data-driven placeholder icon primitives for `ole` (embedded object)
 * elements: the Excel grid, Word document, PDF, Visio diagram, MathType
 * `f(x)`, and generic linked-objects glyphs.
 *
 * Extracted from the identical `rect`/`line`/`text` builders + `ICONS` table
 * that Svelte's `render/ole-view.ts` and Vanilla's
 * `render/elements/ole-icons.ts` both hand-rolled byte-for-byte (down to the
 * shape coordinates). Every binding's OLE renderer maps `OleIconShape[]` onto
 * its own `<rect>`/`<line>`/`<text>` (or `createSvgEl`) primitives; only the
 * DOM/JSX emission stays per binding.
 */
import type { ResolvedOleType } from './ole-renderer-helpers.js';
/** One primitive of a data-driven placeholder icon. */
export interface OleIconShape {
    tag: 'rect' | 'line' | 'text';
    attrs: Record<string, string | number>;
    /** Text content, only present when `tag === 'text'`. */
    text?: string;
}
/** Icon primitives for a resolved OLE type. */
export declare function getOleIconShapes(type: ResolvedOleType): OleIconShape[];
//# sourceMappingURL=ole-icon-primitives.d.ts.map