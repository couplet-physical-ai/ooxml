/**
 * Pure WCAG / PowerPoint-style accessibility aggregation for the PPTX viewer,
 * shared by every binding. No framework imports.
 *
 * Mirrors `ooxml-core/pptx`'s `checkPresentation` entry point, but
 * `checkPresentation` consumes a full `PptxData` object (it reads
 * `data.slides`). The viewer only has the slide array to hand, so
 * {@link collectAccessibilityIssues} re-implements the same aggregation by
 * calling the individual exported `check*` functions over the slides and
 * sorting the result identically (by slide index, then severity:
 * error -> warning -> tip).
 */
import type { AccessibilityCheckOptions, AccessibilityIssue, AccessibilityIssueSeverity, AccessibilityIssueType, PptxSlide } from 'ooxml-core/pptx';
/** Severity groups in display order (errors first, then warnings, then tips). */
export declare const SEVERITY_GROUPS: readonly AccessibilityIssueSeverity[];
/**
 * English headings for each severity group.
 *
 * The fallback, not the source of truth: {@link SEVERITY_LABEL_KEYS} is what a
 * binding should feed its translator. These stay exported because they are the
 * text a caller with no translator gets, and because they are part of the
 * historical public surface of this module.
 */
export declare const SEVERITY_LABELS: Record<AccessibilityIssueSeverity, string>;
/** English label for each issue type; see {@link TYPE_LABEL_KEYS}. */
export declare const TYPE_LABELS: Record<AccessibilityIssueType, string>;
/**
 * `pptx.*` translation key for each severity heading.
 *
 * Vue kept a private copy of this map (and of {@link TYPE_LABEL_KEYS}) inside
 * its panel while Angular, Svelte and Vanilla rendered the English constants
 * above, so the same checker spoke two languages depending on which binding
 * you opened it in. The keys live here now, next to the aggregation they
 * label.
 */
export declare const SEVERITY_LABEL_KEYS: Record<AccessibilityIssueSeverity, string>;
/** `pptx.*` translation key for each issue type. */
export declare const TYPE_LABEL_KEYS: Record<AccessibilityIssueType, string>;
/** Resolves a `pptx.*` key to display text. */
export type AccessibilityTranslate = (key: string) => string;
/** A severity group with its (non-empty) issues, used for rendering. */
export interface AccessibilityIssueGroup {
    severity: AccessibilityIssueSeverity;
    label: string;
    issues: AccessibilityIssue[];
}
/**
 * Run all accessibility checks over the supplied slides and return the issues
 * sorted by slide index, then severity (error -> warning -> tip).
 *
 * Equivalent to core's `checkPresentation`, but operates on a slide array
 * rather than a full `PptxData` object.
 *
 * @param slides - Parsed slides for the current presentation.
 * @param options - Optional check configuration mirroring
 *   {@link AccessibilityCheckOptions}.
 */
export declare function collectAccessibilityIssues(slides: readonly PptxSlide[], options?: AccessibilityCheckOptions): AccessibilityIssue[];
/** Total number of issues in a collected list. */
export declare function countAccessibilityIssues(issues: readonly AccessibilityIssue[]): number;
/**
 * Partition issues into non-empty severity groups in display order
 * (errors -> warnings -> tips).
 *
 * @param translate - The binding's translator. Omit it to get English, which
 *   is what every existing caller did before the keys moved here.
 */
export declare function groupIssuesBySeverity(issues: readonly AccessibilityIssue[], translate?: AccessibilityTranslate): AccessibilityIssueGroup[];
/** Human-readable label for an issue type, translated when a translator is given. */
export declare function issueTypeLabel(type: AccessibilityIssueType, translate?: AccessibilityTranslate): string;
/**
 * Stable-ish track key for an issue (issues have no id of their own).
 */
export declare function issueTrackKey(issue: AccessibilityIssue, index: number): string;
//# sourceMappingURL=accessibility-issues.d.ts.map