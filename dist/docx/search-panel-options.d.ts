import type { FindScope, SearchStoryInfo } from './search-controller.js';
import { type EditorLocale } from './localization.js';
/** Find codes for the Special menu, in Word's order: the English label and the code it inserts. */
export declare const SPECIAL_CODES: ReadonlyArray<readonly [label: string, code: string]>;
/** The Find options of More >>, each with its English label. */
export declare const OPTION_LABELS: readonly [readonly ['wholeWords', 'Find whole words only'], readonly ['wildcards', 'Use wildcards'], readonly ['matchPrefix', 'Match prefix'], readonly ['matchSuffix', 'Match suffix'], readonly ['ignorePunctuation', 'Ignore punctuation characters'], readonly ['ignoreWhitespace', 'Ignore white-space characters']];
/** Word disables these options while Use wildcards is on. */
export declare const WILDCARD_DISABLED: Set<string>;
/**
 * A header or footer as Word names it: "First page header", followed by "-Section 2-" when a
 * section is given.
 */
export declare function headerFooterStoryName(locale: EditorLocale, kind: 'header' | 'footer', slot: 'default' | 'first' | 'even' | undefined, sectionIndex?: number): string;
/** The story a match is in, as Word names it: "Footnotes", "First page header -Section 2-". */
export declare function storyLabel(locale: EditorLocale, story: SearchStoryInfo | undefined): string;
/** A Find In choice by Word's name ("Headers and Footers"); `all` is the entire document. */
export declare function scopeLabel(locale: EditorLocale, scope: FindScope): string;
