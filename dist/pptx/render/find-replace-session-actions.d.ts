/**
 * The Find and Replace bar's actions over a host's store, for {@link FindReplaceSession}.
 *
 * Each action is a transition of `reduceFindReplaceSession` plus what the host has to do about it:
 * commit replaced slides, and show the current match. DOM-free and framework-free.
 */
import type { PptxSlide } from 'ooxml-core/pptx';
import type { FindReplaceScope, FindReplaceSearchChange, FindReplaceSession, FindReplaceTarget } from './find-replace-session.js';
/** Where a host keeps its session. `get` must return what the last `set` stored. */
export interface FindReplaceSessionStore {
    get(): FindReplaceSession;
    set(next: FindReplaceSession): void;
}
/** What the actions read from and do to the host. */
export interface FindReplaceSessionHost {
    /** The slides as they are now. */
    slides(): readonly PptxSlide[];
    /** Commit replaced slides as one undoable edit (history, dirty flag). */
    commit(slides: readonly PptxSlide[], scope: FindReplaceScope): void;
    /** Show a match: go to its slide and select its element (or nothing, for `null`). */
    navigate(target: FindReplaceTarget): void;
}
/** A host's bar actions, each one a transition plus what the host has to do about it. */
export interface FindReplaceSessionActions {
    /** Search with the change applied (a new query, a toggled scope) or, with none, again. */
    search(change?: FindReplaceSearchChange): void;
    setReplacement(replacement: string): void;
    next(): void;
    previous(): void;
    /** Replace the current match; returns how many replacements landed (0 when refused). */
    replaceCurrent(): number;
    replaceAll(): number;
    /** Tell the session the host's slides changed; it searches again only after a replace. */
    slidesChanged(): void;
    close(): void;
}
/**
 * The bar's actions over a host's store. A search, Next, Previous and the search after a replace
 * show the current match through `host.navigate`. After a commit the actions read `host.slides()`
 * again: a host whose state updates synchronously is searched again at once, and one that updates
 * later (React) calls {@link FindReplaceSessionActions.slidesChanged} when its slides land.
 */
export declare function findReplaceSessionActions(store: FindReplaceSessionStore, host: FindReplaceSessionHost): FindReplaceSessionActions;
//# sourceMappingURL=find-replace-session-actions.d.ts.map