/**
 * Shared plumbing for tool executors: the execution context, the write-policy
 * router that decides whether a mutation is staged or applied, and small typed
 * helpers for locating slides / elements inside an updater.
 */
import type { PptxData, PptxElement, PptxSlide } from 'ooxml-core/pptx';
import type { PptxAiBridge, PptxAiSlidesUpdater } from '../bridge.js';
import type { PptxAiWritePolicy } from '../config.js';
import type { ProposalCommit, ProposalStore } from '../proposals.js';
/** Context every tool executor receives. */
export interface AiToolContext {
    bridge: PptxAiBridge;
    proposals: ProposalStore;
    writePolicy: PptxAiWritePolicy;
}
/** A tool executor: validated `input` in, JSON-serialisable output out. */
export type AiToolExecutor = (ctx: AiToolContext, input: unknown) => unknown | Promise<unknown>;
/** Result of routing a write through the policy. */
export interface WriteRouteResult {
    /** True when the change was applied straight to the deck. */
    applied?: boolean;
    /** True when the change was staged for review. */
    staged?: boolean;
    /** Proposal id (present when staged). */
    proposalId?: string;
    /** Whether an explicit user approval is required before applying. */
    requiresApproval?: boolean;
    /** Human-readable change summary. */
    summary: string[];
}
/** A computed change to the deck, on its way through the write policy. */
export interface DeckWrite {
    label: string;
    commit: ProposalCommit;
    before: PptxData;
    after: PptxData;
    /** Destructive tools ask the user under every policy. */
    forceApproval?: boolean;
}
/**
 * Route a write through the active policy. This is the one path to the deck.
 *
 * - `'auto'` applies it now, unless the tool forces approval.
 * - `'stage'` holds it for review; "accept all" may apply it.
 * - `'approve'`, and any `forceApproval` tool such as `delete_slides`, hold it
 *   until the user accepts that one change.
 */
export declare function routeDeckWrite(ctx: AiToolContext, write: DeckWrite): WriteRouteResult;
/** Route a slides updater through the active write policy. */
export declare function routeWrite(ctx: AiToolContext, label: string, updater: PptxAiSlidesUpdater, forceApproval?: boolean): WriteRouteResult;
/** Assert a slide index is in range, returning the slide. */
export declare function requireSlide(slides: PptxSlide[], slideIndex: number): PptxSlide;
/** Find an element by id on a slide, or throw. */
export declare function requireElement(slide: PptxSlide, elementId: string): PptxElement;
/** Generate a fresh element id. */
export declare function newElementId(): string;
/** Generate a fresh slide id. */
export declare function newSlideId(): string;
//# sourceMappingURL=executor-base.d.ts.map