import type { RibbonGroupView } from './ribbon-command-view.js';
export interface ReviewRibbonState {
    editable: boolean;
    spellCheck: boolean;
    canSpellCheck?: boolean;
    canAccessibility?: boolean;
    accessibilityOpen?: boolean;
    canLanguage?: boolean;
    languageHidden?: boolean;
    canCompare?: boolean;
    canComments?: boolean;
    commentsOpen?: boolean;
    /** Comments on the current slide (the New Comment badge and Delete Slide Comments). */
    commentCount?: number;
    /** Comments in the whole presentation (Previous / Next / Delete All). */
    totalCommentCount?: number;
    /** The binding wires Previous / Next / Delete to its slides. */
    canNavigateComments?: boolean;
    /** A comment is current (reached with Previous / Next, or picked in the panel). */
    hasActiveComment?: boolean;
}
type Translate = (key: string) => string;
/** Seven canonical groups with host-controlled availability and native intents. */
export declare function buildReviewRibbon(t: Translate, state: ReviewRibbonState): RibbonGroupView[];
export {};
//# sourceMappingURL=ribbon-review-commands.d.ts.map