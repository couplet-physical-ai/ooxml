import type { TextSegment } from 'ooxml-core/pptx';
/** Highest OOXML outline/list level (`a:pPr/@lvl` accepts `0..8`). */
export declare const MAX_BULLET_LIST_LEVEL = 8;
export type InlineListTabDirection = 'demote' | 'promote';
export type InlineListTabIndentResult = {
    handled: false;
} | {
    handled: true;
    changed: boolean;
    textSegments: TextSegment[];
};
/**
 * Resolve Tab (`demote`) and Shift+Tab (`promote`) inside an inline text editor.
 *
 * - `demote`: applies when the caret is at the start of a bulleted/numbered
 *   paragraph or when a multi-paragraph selection covers at least one
 *   bulleted/numbered paragraph. Levels clamp at {@link MAX_BULLET_LIST_LEVEL}.
 * - `promote`: applies when the caret or selection covers at least one
 *   bulleted/numbered paragraph (at any caret position). Levels clamp at `0`.
 * - Returns `{ handled: false }` when the key should fall back to normal
 *   behavior (inserting `\t` for Tab, or suppressing focus exit for Shift+Tab).
 */
export declare function applyInlineListTabIndent(segments: readonly TextSegment[], bodyRange: {
    start: number;
    end: number;
}, direction: InlineListTabDirection): InlineListTabIndentResult;
//# sourceMappingURL=inline-list-tab.d.ts.map