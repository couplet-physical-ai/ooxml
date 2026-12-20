/**
 * Bring a Format pane section into view after a launcher asked for it, and
 * map the older context-menu anchors onto section ids.
 *
 * @module render/inspector/format-section-reveal
 */
import type { InspectorSectionAnchor } from '../context-menu-inspector-anchor.js';
import type { FormatSectionId } from './format-sections.js';
/** The section a context-menu anchor opens (Format Shape: Fill, Size and Position, Alt Text). */
export declare function formatSectionForAnchor(anchor: InspectorSectionAnchor): FormatSectionId;
/** The section element of `section` inside `root`, when rendered. */
export declare function findFormatSection(root: ParentNode, section: FormatSectionId): HTMLElement | null;
/**
 * Scroll `section` into view and, with `focus`, move focus to its heading. A
 * section that is not rendered (hidden by the host, or not mounted yet) is
 * skipped; returns whether it was found.
 */
export declare function revealFormatSection(root: ParentNode, section: FormatSectionId, options?: {
    focus?: boolean;
}): boolean;
//# sourceMappingURL=format-section-reveal.d.ts.map