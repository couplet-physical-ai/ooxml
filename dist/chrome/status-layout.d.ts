/** What a status bar shows at a given width; the product decides what each part is. */
export interface StatusLayout {
    /** The word count (lowest priority text after the language). */
    words: boolean;
    /** The proofing language. */
    language: boolean;
    /** The view switcher. */
    views: boolean;
    /** Show the page counter as "1/3" (the full text moves to its tooltip). */
    compactPage: boolean;
    /** How many selection aggregates (sum, average, count) fit. */
    stats: number;
}
/**
 * Office drops status items from least to most important as the bar narrows: extra aggregates, the
 * language, the view switcher, the word count, then the last aggregate. The page or cell mode, the
 * notes button and the zoom control always stay. A width of 0 (not measured yet) shows everything.
 */
export declare function statusLayout(width: number): StatusLayout;
/** Calls `onChange` with the bar's width whenever it changes; returns a stop function. */
export declare function watchStatusWidth(element: HTMLElement, onChange: (width: number) => void): () => void;
/** "Page 2 of 5" as "2/5" in any locale: its numbers only; text without two numbers is kept. */
export declare function compactPageText(text: string): string;
