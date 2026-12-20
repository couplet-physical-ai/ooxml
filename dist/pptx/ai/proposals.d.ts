/**
 * {@link ProposalStore} - the staging area for AI-proposed writes.
 *
 * A proposal records what a tool changed, not the deck it produced. Applying
 * one replays those changes on the deck as it is at that moment, so several
 * proposals and the user's later edits all survive. A proposal whose target has
 * since changed is not applied: it stays listed with a conflict for the user to
 * discard or retry. Each applied proposal is one undoable history entry.
 *
 * Proposals belong to the presentation load they were made on
 * ({@link PptxAiBridge.getDeckLoad}). Editing the deck, slide masters and
 * layouts included, keeps them; once another load replaces the deck every
 * staged proposal is dropped, so none can be listed or applied to another
 * presentation, and {@link ProposalStore.discarded} tells the panel to say so.
 * Every store on one bridge shares what is staged, so a panel rebuilt on the
 * same bridge keeps the proposals, or says that a load dropped them.
 */
import type { PptxData } from 'ooxml-core/pptx';
import type { PptxAiBridge, PptxAiSlidesUpdater } from './bridge.js';
import type { AiChangeAnimator } from './change-animator.js';
import type { DeckChange } from './deck-delta.js';
/** Which bridge write commits a proposal. */
export type ProposalCommit = 'slides' | 'theme' | 'deck';
/** A write a tool computed, before it is staged. */
export interface ProposedWrite {
    label: string;
    commit: ProposalCommit;
    before: PptxData;
    after: PptxData;
    /** The user must accept this one by itself; "accept all" leaves it pending. */
    requiresApproval: boolean;
}
/** Public (serialisable) view of a proposal, without its recorded changes. */
export interface ProposalView {
    /** Stable id for accept/revert. */
    id: string;
    /** Short label used as the history-entry name when applied. */
    label: string;
    /** Human-readable change lines. */
    summary: string[];
    /** Epoch ms when staged. */
    createdAt: number;
    /** The user must accept this proposal by itself. */
    requiresApproval: boolean;
    /** Set when applying failed because the target changed after staging. */
    conflict?: string;
}
/** A pending, not-yet-applied write. */
export interface StagedProposal extends ProposalView {
    commit: ProposalCommit;
    changes: DeckChange[];
}
/** The whole deck as the bridge sees it now. Shares objects with the editor: do not mutate. */
export declare function readLiveDeck(bridge: PptxAiBridge): PptxData;
export declare class ProposalStore {
    private readonly bridge;
    private readonly animator?;
    private readonly staging;
    constructor(bridge: PptxAiBridge, animator?: AiChangeAnimator | undefined);
    /** The proposals staged on the open deck; an earlier load's are dropped first. */
    private get proposals();
    /**
     * Whether loading another presentation (or joining a room that replaced the
     * slides) dropped staged proposals. It stays set until a proposal is staged
     * or the store is cleared, so a panel can show why its list emptied.
     */
    get discarded(): boolean;
    /** Stage a computed write without touching the deck. */
    propose(write: ProposedWrite): StagedProposal;
    /** Stage a slides updater, computing its effect on a copy of the current slides. */
    stage(label: string, updater: PptxAiSlidesUpdater, options?: {
        requiresApproval?: boolean;
    }): StagedProposal;
    private replaySlides;
    /** Replay a proposal on the current deck. Returns the conflict when it no longer fits. */
    private commit;
    private settle;
    private ordered;
    /** List staged proposals (oldest first), without their recorded changes. */
    list(): ProposalView[];
    /** Number of staged proposals. */
    get size(): number;
    /** Look up one proposal's serialisable view. */
    get(id: string): ProposalView | undefined;
    /**
     * Replay a staged proposal on the live deck as a single history entry and
     * remove it. Returns `false` when the id is unknown or the proposal conflicts;
     * a conflicting proposal stays listed with its `conflict` set.
     */
    apply(id: string): boolean;
    /** Drop a staged proposal without applying it. */
    revert(id: string): boolean;
    /**
     * Apply staged proposals in staged order, each as its own history entry.
     * Proposals that need individual approval stay pending, and so do conflicts.
     * Returns the number applied.
     */
    acceptAll(): number;
    /** Drop all staged proposals without applying them. */
    clear(): void;
}
//# sourceMappingURL=proposals.d.ts.map