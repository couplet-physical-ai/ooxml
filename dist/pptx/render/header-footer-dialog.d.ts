import type { PptxHeaderFooter } from 'ooxml-core/pptx';
/**
 * Clone a `PptxHeaderFooter` into a fresh draft object for the Header & Footer
 * dialog to mutate locally, without touching the committed value until the
 * user applies the change.
 */
export declare function cloneHeaderFooterDraft(value: PptxHeaderFooter | undefined): PptxHeaderFooter;
/** Merge a partial change into a Header & Footer draft, returning a new object. */
export declare function patchHeaderFooterDraft(draft: PptxHeaderFooter, patch: Partial<PptxHeaderFooter>): PptxHeaderFooter;
/** Whether the fixed-date text input should show, given the current draft. */
export declare function isHeaderFooterDateTextVisible(draft: PptxHeaderFooter): boolean;
/** Whether the header text input should show, given the current draft. */
export declare function isHeaderFooterHeaderTextVisible(draft: PptxHeaderFooter): boolean;
/** Whether the footer text input should show, given the current draft. */
export declare function isHeaderFooterFooterTextVisible(draft: PptxHeaderFooter): boolean;
//# sourceMappingURL=header-footer-dialog.d.ts.map