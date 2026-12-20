import type { TagEdge } from './content-control-tag-widgets.js';
/** The two ends of a tag, with the marker of a paragraph, row or cell tag. */
export declare function tagEnds(doc: Document, edge: TagEdge, inline: boolean): Element[];
/**
 * The tag box's own style: Word's advance (title offset, padding and minimum), a box that puts
 * the outline 1.68 pt below the body baseline and the title 3 pt above it, and margins that give
 * a tagged line the same minimum height as in Print Layout, so lines do not jump between views.
 * Under exact line spacing Print Layout keeps the line's fixed height, so the margins cancel the
 * box instead and the tag takes no room above or below the baseline.
 */
export declare function tagBoxStyle(edge: TagEdge, inline: boolean, exact?: boolean): Partial<CSSStyleDeclaration>;
