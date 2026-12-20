/**
 * collaboration-live-patch.ts: interim ("live preview") writes straight into
 * the shared Y.Doc, bypassing each binding's slides state.
 *
 * Editors keep gestures out of framework state until pointer-up/blur. Patch
 * each element's Y.Map directly so peers see those pending edits live:
 *
 *  - geometry scalars (x / y / width / height / rotation) are set in place
 *  - mounted text sessions merge observed native intent; their legacy
 *    whole-draft preview channel is suppressed while the session owns the text
 *  - writes are throttled (~1 per 50ms) with a trailing write, plus an
 *    explicit `flush()` for gesture end; borrowed sessions opt into immediate
 *    writes so the host can revoke readiness without losing accepted edits
 *  - LOCAL_SYNC_ORIGIN lets document observers skip local echoes
 * It is dormant until configure receives a live document and factories.
 */
import type { PptxElement, PptxSlide } from 'ooxml-core/pptx';
import type { LiveGeometryPatch, LiveTextSource } from './collaboration-live-patch-target.js';
import type { YDocLike, YjsFactories } from './collaboration-sync.js';
import type { CollaborationTextTarget } from './collaboration-text-target.js';
export { findElementYMap, MAX_LIVE_TEXT_LENGTH } from './collaboration-live-patch-target.js';
export type { LiveGeometryPatch, LiveTextSource } from './collaboration-live-patch-target.js';
export type { CollaborationTextTarget, CollaborationInlineSnapshot, } from './collaboration-text-target.js';
/** Default gap between interim doc writes. */
export declare const LIVE_PATCH_THROTTLE_MS = 50;
export interface CollaborationLivePatcherOptions {
    /** Minimum gap between doc writes in ms (default {@link LIVE_PATCH_THROTTLE_MS}). */
    throttleMs?: number;
}
export interface CollaborationLivePatcher {
    /** Bind a mounted native editor; its handle must be disposed on unmount. */
    beginTextEdit?: (slideId: string | undefined, elementId: string, onChange?: () => void, ownsModel?: (element: PptxElement) => boolean) => CollaborationTextTarget | undefined;
    /** Attach a live doc (or `null` to go dormant). Pending patches are dropped. */
    configure: (doc: YDocLike | null, factories: YjsFactories | null, 
    /** Publish synchronously when the host may revoke write readiness at any time. */
    immediate?: boolean, 
    /** Origin for this editor's writes; defaults to the legacy shared origin. */
    origin?: unknown) => void;
    /** True when a doc + factories are attached, i.e. patches will be written. */
    isActive: () => boolean;
    /** Queue interim geometry for an element. */
    patchGeometry: (slideId: string | undefined, elementId: string, geometry: LiveGeometryPatch) => void;
    /** Queue interim text for an element (remapped over `source`'s segments). */
    patchText: (slideId: string | undefined, elementId: string, text: string, source?: LiveTextSource) => void;
    /** Write everything queued right now (call on gesture end / edit commit). */
    flush: () => void;
    /** Drop pending work, cancel timers and detach the doc. */
    dispose: () => void;
}
export declare function createCollaborationLivePatcher(options?: CollaborationLivePatcherOptions): CollaborationLivePatcher;
/**
 * Publish the interim inline-editor text for `elementId` on `slide`. Reads the
 * element's pre-edit segments/style so the remap keeps per-run formatting (and
 * equation/field metadata). Safe to call on every keystroke: it no-ops when
 * collaboration is off, the slide/element is unknown, or the element carries no
 * text.
 */
export declare function publishLiveInlineText(patcher: CollaborationLivePatcher | null | undefined, slide: PptxSlide | undefined, elementId: string | null | undefined, text: string): void;
/** Publish interim geometry for `elementId` on the slide with id `slideId`. */
export declare function publishLiveGeometry(patcher: CollaborationLivePatcher | null | undefined, slideId: string | undefined, elementId: string | null | undefined, geometry: LiveGeometryPatch): void;
//# sourceMappingURL=collaboration-live-patch.d.ts.map