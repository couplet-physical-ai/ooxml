/**
 * Pure helpers for the hyperlink-edit dialog, shared by every binding.
 *
 * Builds the `{ actionClick }` merge patch from a URL + tooltip draft, storing
 * the link on the element-level `actionClick` field (a `PptxAction`):
 *  - **Set:** `{ actionClick: { ...existing, url, tooltip } }` (any preexisting
 *    OOXML `action` verb on the element is preserved so slide-jump links
 *    survive).
 *  - **Clear:** `{ actionClick: undefined }` (empty URL, an unsafe URL, or an
 *    explicit "Remove link").
 *
 * Reuses the URL-safety guard from `hyperlink-security` so the dialog never
 * applies an unsafe href (e.g. `javascript:` / `data:`).
 */
import type { PptxElement } from 'ooxml-core/pptx';
/** Whether the element already has a hyperlink URL set. */
export declare function hasExistingLink(element: PptxElement | null): boolean;
/** The current URL + tooltip seeded into the form from an element. */
export interface HyperlinkDraft {
    url: string;
    tooltip: string;
}
/** Read the element's current `actionClick.url` / `.tooltip` into a draft. */
export declare function seedHyperlinkDraft(element: PptxElement | null): HyperlinkDraft;
/**
 * Build the merge patch for applying the dialog's draft to an element.
 *
 * Returns `{ actionClick: undefined }` (a clearing patch) when:
 *  - the trimmed URL is empty, or
 *  - the URL is unsafe (blocked scheme) and is NOT a preserved `ppaction://`
 *    verb.
 *
 * Otherwise returns `{ actionClick: { ...existing, url, tooltip } }`, dropping
 * the tooltip when blank and preserving any existing OOXML `action` verb.
 */
export declare function buildHyperlinkPatch(element: PptxElement, draft: HyperlinkDraft): Partial<PptxElement>;
/** A patch that clears the element's hyperlink entirely. */
export declare function buildClearHyperlinkPatch(): Partial<PptxElement>;
//# sourceMappingURL=hyperlink-dialog.d.ts.map