import type { ResolvedOleType } from '../../index.js';
/**
 * Type-specific OLE placeholder icons, vanilla port of the inline SVG icons in
 * Vue's `OleRenderer.vue` (Excel grid, Word document, PDF, Visio diagram,
 * MathType `f(x)`, and a generic linked-objects glyph). The shape data lives
 * in `pptx-viewer-shared` (`getOleIconShapes`); this module only maps each
 * {@link OleIconShape} onto its `<rect>`/`<line>`/`<text>` DOM primitive.
 */
/** Build the 36x36 placeholder icon `<svg>` for a resolved OLE type. */
export declare function buildOleIcon(doc: Document, type: ResolvedOleType, color: string): SVGSVGElement;
//# sourceMappingURL=ole-icons.d.ts.map