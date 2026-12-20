/**
 * Shared session model for the PowerPoint Find and Replace bar.
 *
 * Searching and replacing are the core's (`findInSlides`, `applyFindReplacements`). What the bar
 * does with them while it is open is the same in every binding, so it lives here: the query, the
 * replacement and the four scopes, the match list and the current match, Next and Previous with
 * wrap-around, the "n of N" status, Replace and Replace All, the search that runs again once the
 * replaced slides land (and not on every ordinary edit), and the matches a closed bar drops.
 *
 * The session is a plain value each host keeps in its own reactive container:
 * {@link reduceFindReplaceSession} is the only place it changes; {@link findReplaceStatus},
 * {@link findReplaceTarget} and {@link planFindReplace} derive from it; and
 * `findReplaceSessionActions` (`find-replace-session-actions.ts`) binds the bar's actions to the
 * host's store, its slides, its commit and its navigation.
 *
 * DOM-free and framework-free.
 */
import type { PptxSlide } from 'ooxml-core/pptx';
import type { FindResult } from './find-replace.js';
/** The bar's four search scopes. */
export interface FindReplaceOptions {
    readonly matchCase: boolean;
    readonly includeNotes: boolean;
    readonly includeChartTitles: boolean;
    readonly includeChartData: boolean;
}
/** The scopes a new bar starts with, in every binding. */
export declare const DEFAULT_FIND_REPLACE_OPTIONS: FindReplaceOptions;
/** Replace (the current match) or Replace All. */
export type FindReplaceScope = 'current' | 'all';
/** A replace was applied; the search runs again once the host's slides are no longer `base`. */
export interface FindReplacePendingRefind {
    readonly scope: FindReplaceScope;
    /** The plan's own search of `base`: where the replaced match was in it, and how many it found. */
    readonly index: number;
    readonly count: number;
    /** The slides the replace was applied to. */
    readonly base: readonly PptxSlide[];
}
export interface FindReplaceSession {
    readonly query: string;
    readonly replacement: string;
    readonly options: FindReplaceOptions;
    readonly matches: readonly FindResult[];
    /** Zero-based current match; -1 when there is none. */
    readonly current: number;
    readonly pendingRefind: FindReplacePendingRefind | null;
}
/** A session before the user has typed anything. */
export declare const INITIAL_FIND_REPLACE_SESSION: FindReplaceSession;
/** A change to the query or the scopes; whatever it leaves out stays as it is. */
export interface FindReplaceSearchChange {
    readonly query?: string;
    readonly options?: Partial<FindReplaceOptions>;
}
/** Which matches to apply, found again in the slides the plan was made for. */
export interface FindReplacePlan {
    readonly scope: FindReplaceScope;
    readonly matches: readonly FindResult[];
    readonly replacement: string;
    /**
     * That search: how many matches it found, and the current match's place among them (-1 for
     * Replace All). The session's own list can be stale (an ordinary edit leaves it alone), so the
     * search after the replace counts from these.
     */
    readonly count: number;
    readonly index: number;
}
export type FindReplaceSessionEvent = 
/** Search `slides` (after applying the change); the cursor goes to the first match. */
({
    readonly type: 'search';
    readonly slides: readonly PptxSlide[];
} & FindReplaceSearchChange) | {
    readonly type: 'setReplacement';
    readonly replacement: string;
}
/** Next (1) or Previous (-1), wrapping around the ends. */
 | {
    readonly type: 'step';
    readonly direction: 1 | -1;
}
/** `plan` was applied to `slides`: search again once the host's slides have changed. */
 | {
    readonly type: 'replaced';
    readonly plan: FindReplacePlan;
    readonly slides: readonly PptxSlide[];
}
/** The host's slides are now `slides`. Searches again only while a replace waits for them. */
 | {
    readonly type: 'slidesChanged';
    readonly slides: readonly PptxSlide[];
}
/** The bar closed: the matches go; the query, replacement and scopes stay for the next open. */
 | {
    readonly type: 'close';
};
/** The one transition function. Returns `session` itself when the event changes nothing. */
export declare function reduceFindReplaceSession(session: FindReplaceSession, event: FindReplaceSessionEvent): FindReplaceSession;
/** The `{{current}} of {{total}}` parameters: `current` is 1-based, 0 when there is no match. */
export interface FindReplaceStatus {
    readonly current: number;
    readonly total: number;
}
export declare function findReplaceStatus(session: Pick<FindReplaceSession, 'matches' | 'current'>): FindReplaceStatus;
/** Where a match is: the host goes to the slide and selects the element (none for notes). */
export interface FindReplaceTarget {
    readonly slideIndex: number;
    readonly elementId: string | null;
}
/** The current match as a navigation descriptor, or null when there is none. */
export declare function findReplaceTarget(session: Pick<FindReplaceSession, 'matches' | 'current'>): FindReplaceTarget | null;
/**
 * What Replace (`current`) or Replace All (`all`) would apply to `slides`, or null when it is
 * refused: there is nothing to replace, a match is read-only (linked or shared chart text), or the
 * current match is no longer in `slides` (the deck changed after the search, so its offsets would
 * no longer point at the query).
 */
export declare function planFindReplace(session: FindReplaceSession, slides: readonly PptxSlide[], scope: FindReplaceScope): FindReplacePlan | null;
//# sourceMappingURL=find-replace-session.d.ts.map