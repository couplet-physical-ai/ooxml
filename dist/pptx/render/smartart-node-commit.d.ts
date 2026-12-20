/**
 * The element patch an on-canvas SmartArt node edit commits (framework-agnostic).
 *
 * Both the 2D renderer and the 3D view's input layer edit a node's text or
 * fill the same way: apply the core op, then rebuild the drawing shapes if a
 * structural edit cleared them. Doing that in one place keeps the 3D view from
 * committing a different result than the 2D one for the same gesture.
 *
 * @module smartart-node-commit
 */
import type { PptxElement, PptxSmartArtData } from 'ooxml-core/pptx';
/** `smartArtData` after setting a node's text, or `null` when nothing changed. */
export declare function commitSmartArtNodeText(element: PptxElement, nodeId: string, text: string): PptxSmartArtData | null;
/** `smartArtData` after setting a node's fill colour, or `null` when nothing changed. */
export declare function commitSmartArtNodeFill(element: PptxElement, nodeId: string, fill: string): PptxSmartArtData | null;
//# sourceMappingURL=smartart-node-commit.d.ts.map