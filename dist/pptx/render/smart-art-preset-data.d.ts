/**
 * smart-art-preset-data.ts: builds the in-memory SmartArt data model for an
 * insert-gallery preset. Single source of truth shared by every binding's
 * insert handler and its dialog preview, so the gallery preview always shows
 * exactly the diagram that insertion produces.
 */
import type { PptxSmartArtData, PptxSmartArtNode, SmartArtLayout } from 'ooxml-core/pptx';
/** Produces the node id for the preset item at `index`. */
export type SmartArtPresetNodeIdFactory = (index: number) => string;
/**
 * Build the node tree a preset inserts: one node per default item, with
 * hierarchy layouts parenting every later node under the first (root) node.
 */
export declare function buildSmartArtPresetNodes(layout: SmartArtLayout, defaultItems: string[], idFor?: SmartArtPresetNodeIdFactory): PptxSmartArtNode[];
/**
 * Build the complete `PptxSmartArtData` for a preset, using the same default
 * colour scheme and style intensity the insert handlers apply.
 */
export declare function buildSmartArtPresetData(layout: SmartArtLayout, defaultItems: string[], idFor?: SmartArtPresetNodeIdFactory): PptxSmartArtData;
//# sourceMappingURL=smart-art-preset-data.d.ts.map