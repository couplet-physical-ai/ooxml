/**
 * collaboration-writeback.ts: elected-writer (role 'owner') PPTX write-back.
 *
 * Only the session owner persists snapshots, eliminating last-save-wins races.
 * On a debounced trigger it reloads the retained source bytes, overlays the
 * live Y.Doc slides (optionally merging back a binding's separately-stored
 * master/layout template elements via `mergeTemplateElements`, so template
 * edits survive), re-serializes to PPTX bytes, and hands them to
 * `config.onWriteBack`.
 *
 * Framework-agnostic: every binding shares this scheduling policy. Bindings
 * with a retained serializer provide it through `serialize`; other bindings
 * use the source-byte reload path below.
 */
import { type CollaborationWriteBackState } from 'ooxml-core/collab/light';
import type { PptxElement, PptxHandlerSaveOptions, PptxSlide } from 'ooxml-core/pptx';
import type { CollaborationConfig } from '../types.js';
import type { YDocLike } from './collaboration-sync.js';
export interface WriteBackDeps {
    /** The live Y.Doc, or null when disconnected. */
    getYDoc: () => YDocLike | null;
    /** Reuse a binding's retained serializer, with cancellation checks between awaits. */
    serialize?: (isCurrent: () => boolean) => Promise<Uint8Array | null> | Uint8Array | null;
    /** The retained source PPTX bytes to reload before overlaying Y.Doc slides. */
    getSourceBytes?: () => Uint8Array | null;
    /** The per-slide master/layout template element store to merge back. */
    getTemplateElements?: () => Record<string, PptxElement[]>;
    /**
     * Merge template (master/layout) elements back into the broadcast
     * (template-free) slides before saving. Defaults to a passthrough that
     * ignores `getTemplateElements` when omitted, for bindings without
     * template-mode editing.
     */
    mergeTemplateElements?: (slides: PptxSlide[], templateElements: Record<string, PptxElement[]>) => PptxSlide[];
    /**
     * Session-level save options (view properties, table styles, tags, deck
     * properties, ...) to persist alongside the Y.Doc slides, built the same
     * way as the binding's own Save/Export path (`buildDeckSaveOptions` in
     * `render/deck-save-options`). Without this the write-back reloaded the
     * source bytes and called `handler.save(merged)` with NO options, so an
     * owner's write-back file silently dropped every session-level edit that
     * lives outside `slides` (table style edits, view toggles, tags, deck
     * properties, ...) even though those edits were visible on screen and
     * would have been saved by a manual Ctrl+S. Omitted for a binding that has
     * not wired it yet, which reproduces the pre-existing (options-less) save.
     */
    getSaveOptions?: () => PptxHandlerSaveOptions | undefined;
    /** Called whenever the write-back status changed; read it with `getState()`. */
    onWriteBackStatus?: () => void;
}
export type WriteBackConfig = Pick<CollaborationConfig, 'role' | 'onWriteBack' | 'writeBackDebounceMs' | 'writeBackRetry' | 'externalSession'>;
export interface WriteBackScheduler {
    /** Debounce a write-back for the given session (no-op unless role 'owner'). */
    schedule: (config: WriteBackConfig) => void;
    /** Cancel any pending write-back. */
    cancel: () => void;
    /** Write a pending change now; resolves once the host acknowledged it. */
    flush: () => Promise<void>;
    /** The status for the collaboration state; undefined until a write-back was scheduled. */
    getState: () => CollaborationWriteBackState | undefined;
}
/**
 * The PowerPoint write-back: the shared `createWriteBackScheduler` of `ooxml-core/collab` (debounce,
 * one write in flight, promise acknowledgement, retry, status) with PowerPoint's serialisation,
 * the owner and session-readiness gates, and a flush on `pagehide` and when the page is hidden
 * (registered while a change is waiting; browsers do not wait for async work on unload).
 */
export declare function createWriteBackScheduler(deps: WriteBackDeps): WriteBackScheduler;
//# sourceMappingURL=collaboration-writeback.d.ts.map