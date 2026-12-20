import { Plugin } from 'prosemirror-state';
import { type ReviewMarkup } from './review-balloons.js';
/**
 * All Markup shows insertions/deletions as authored (default CSS from schema.ts's marks).
 * No Markup (final) hides deleted text and shows insertions unmarked, matching the resulting document.
 * Original hides inserted text and shows deletions unmarked. Style plugins project prior run and
 * paragraph formatting; structural revision display still needs implementation.
 * Simple Markup is approximated as No Markup with a change indicator; per-line change bars are not
 * implemented, so it is visually identical to No Markup today (see docs/parity-roadmap.md).
 */
export type { ReviewDisplayMode } from 'ooxml-core/docx';
import type { DocumentModel, ReviewDisplayMode } from 'ooxml-core/docx';
/** Hides insertion or deletion runs via decorations rather than mutating the document. */
export declare function reviewDisplayPlugin(getMode: () => ReviewDisplayMode, getMarkup?: () => ReviewMarkup, getModel?: () => DocumentModel | undefined): Plugin;
