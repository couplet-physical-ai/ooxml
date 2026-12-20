/**
 * WCAG 2.5.3 (Label in Name) for unit tests: a control's accessible name must contain the text it
 * shows. The comparison follows axe's `label-content-name-mismatch`, which the accessibility gates
 * run in a browser: words in order, ignoring case, punctuation, symbols and parentheticals, with
 * words split the way `Intl.Segmenter` splits them (so Chinese compares word by word). A shown text
 * of a single letter, or the font samples `Aa` and `Abc`, is not a label.
 */
/** Whether `name` contains every word of `label`, contiguously and in order. */
export declare function labelInName(label: string, name: string): boolean;
/**
 * Each control under `root` (and in the open shadow roots below it) whose `aria-label` leaves out
 * the text it shows, as `"shown" -> "name"`.
 */
export declare function labelNameMismatches(root: ParentNode): string[];
