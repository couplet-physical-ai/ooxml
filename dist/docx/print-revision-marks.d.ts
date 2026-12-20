import type { InlineRevisionStyle } from 'ooxml-core/docx';
import type { LayoutFloatBox, LayoutLine } from 'ooxml-core/docx/layout';
/**
 * Marks a text fragment inside a tracked change. Its colour is the author's unless a host sets
 * `--dve-revision-color` (the property Draft view colours changes with) on the page or on these
 * classes, so it can recolour changes without `!important` over an inline colour.
 */
export declare function markRevisedText(element: HTMLElement, style: InlineRevisionStyle): void;
/**
 * Marks a picture, shape, chart or text box inside a tracked change: Draft view's classes and
 * an outline in the change's colour (`print.css`); a deleted one is also faded, so a deleted
 * drawing and the inserted one replacing it can be told apart where they overlap.
 */
export declare function markRevisedDrawing(element: HTMLElement, style: InlineRevisionStyle): void;
/** Where the anchors of a page's revised floating drawings sit, by paragraph. */
export type RevisedAnchors = ReadonlyMap<string, readonly number[]>;
export declare function revisedFloatAnchors(floats: readonly LayoutFloatBox[] | undefined): RevisedAnchors | undefined;
/** Whether `line` of paragraph `blockId` holds the anchor of a revised floating drawing. */
export declare function holdsRevisedAnchor(line: LayoutLine, blockId: string, anchors: RevisedAnchors | undefined): boolean;
