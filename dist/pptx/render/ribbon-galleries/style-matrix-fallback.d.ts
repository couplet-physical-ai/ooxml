/**
 * An approximate `<p:style>` resolver for when no handler is available
 * (previews rendered before a deck is loaded, or a host that built the viewer
 * without one). It follows the Office 2013-2022 theme's format scheme: fill 1
 * solid, fills 2/3 flattened to the reference colour, outlines 1/1.5/2 pt,
 * effect 3 a soft drop shadow. The real path is
 * `PptxHandler.resolveStyleMatrixReferences`.
 *
 * @module render/ribbon-galleries/style-matrix-fallback
 */
import type { ResolvedStyleMatrix, XmlObject } from 'ooxml-core/pptx';
export declare function fallbackResolveStyleMatrix(styleXml: XmlObject, colorMap: Readonly<Record<string, string>> | undefined): ResolvedStyleMatrix;
//# sourceMappingURL=style-matrix-fallback.d.ts.map