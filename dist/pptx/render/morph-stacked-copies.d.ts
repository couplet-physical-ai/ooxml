/**
 * Incoming elements that are near-exact copies stacked on one another.
 *
 * PowerPoint dissolves a slide's new objects in as one layer, so two copies
 * of the same glyph a pixel or two apart read as one glyph the whole way in.
 * Each binding fades every element on its own, and two half-transparent
 * copies show both of their edges: issue #141's slide 7 stacks two "L" text
 * boxes 2px apart, and the morph from slide 6 drew a doubled "L" until the
 * fade finished. Only the topmost copy fades; the ones beneath hold until the
 * last frame, where the opaque copy above already covers them.
 *
 * @module render/morph-stacked-copies
 */
import type { PptxElement } from 'ooxml-core/pptx';
/**
 * Ids of the incoming elements that a later (higher) element in `elements`
 * copies. `elements` is in paint order, bottom first.
 */
export declare function coveredStackedCopyIds(elements: readonly PptxElement[]): Set<string>;
//# sourceMappingURL=morph-stacked-copies.d.ts.map