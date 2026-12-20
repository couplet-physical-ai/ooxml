/**
 * element-clipboard.ts: framework-agnostic cut/copy/paste codec for slide
 * elements.
 *
 * Two layers, shared by every binding's clipboard handlers:
 *
 * 1. In-memory payload: {@link buildElementClipboardPayload} deep-clones the
 *    copied element (so later edits never mutate the clipboard) and
 *    {@link cloneElementForPaste} produces the pasted clone with a fresh id
 *    (template-prefix aware, see {@link makeCloneId}) and the standard
 *    {@link PASTE_OFFSET_PX} cascade offset.
 * 2. String codec: {@link serializeElementClipboard} /
 *    {@link deserializeElementClipboard} convert elements to/from a marked,
 *    versioned JSON string so bindings can round-trip elements through the
 *    system clipboard (or postMessage). Binary fields (e.g. an embedded chart
 *    workbook `Uint8Array`) are base64-tagged so they survive the round trip;
 *    unknown or foreign clipboard text is rejected with `null`.
 *
 * @module render/element-clipboard
 */
import type { PptxElement } from 'ooxml-core/pptx';
import { makeStoreAwareId, reassignDescendantIds } from 'ooxml-core/pptx';
/** MIME type bindings should use when writing the payload as a custom clipboard format. */
export declare const ELEMENT_CLIPBOARD_MIME_TYPE = "application/x-pptx-viewer-elements+json";
/** Marker identifying a serialized element-clipboard payload. */
export declare const ELEMENT_CLIPBOARD_MARKER = "pptx-viewer/elements";
/** Current codec version; {@link deserializeElementClipboard} rejects others. */
export declare const ELEMENT_CLIPBOARD_VERSION = 1;
/** Standard paste/duplicate cascade offset in px (applied to both axes). */
export declare const PASTE_OFFSET_PX = 20;
/** In-memory clipboard payload stored when an element is copied or cut. */
export interface ElementClipboardPayload {
    element: PptxElement;
    isTemplate: boolean;
}
/** Decoded multi-element clipboard data produced by the string codec. */
export interface ElementClipboardData {
    elements: PptxElement[];
    isTemplate: boolean;
}
/** Options for {@link cloneElementForPaste} / {@link prepareElementsForPaste}. */
export interface PasteCloneOptions {
    /**
     * Whether the clone is inserted into the template (master/layout) store, so
     * its fresh id must keep a template prefix (see {@link makeCloneId}).
     */
    intoTemplate?: boolean;
    /** Horizontal paste offset in px (default {@link PASTE_OFFSET_PX}). */
    offsetX?: number;
    /** Vertical paste offset in px (default {@link PASTE_OFFSET_PX}). */
    offsetY?: number;
}
/** Generate a unique element id (`el-<timestamp>-<random>`). */
export declare function generateElementId(): string;
/**
 * Build the id for a pasted / duplicated clone so that it routes to the same
 * store it is inserted into.
 *
 * In edit-template mode the clone lands in the template store, so it must keep
 * a template (`master-` / `layout-`) prefix; otherwise later edits (which route
 * by id prefix) would target the wrong store and be lost. Outside template mode
 * a normal id is generated.
 *
 * This is core's `makeStoreAwareId` under the name the bindings already import.
 * The clipboard used to carry its own copy of the rule, so a paste and an
 * ungroup could drift apart in how they mint ids; both now mint the same way.
 */
export declare const makeCloneId: typeof makeStoreAwareId;
/**
 * Re-id the DESCENDANTS of an already-cloned element, in place. Re-exported
 * from core (`utils/group-ops`), which owns the canonical implementation that
 * paste, duplicate and ungroup all share.
 *
 * Only the root of a pasted or promoted subtree used to be re-ided, which was
 * invisible while a group could hold nothing but leaves and is not once a group
 * can hold a group. Two things go wrong when the inside of a subtree keeps its
 * original ids:
 *
 * - **Paste duplicates them.** Element ids are written back out as
 *   `p:cNvPr/@id`, and an animation's `p:spTgt/@spid` then names two shapes at
 *   once, so the deck animates the wrong one. Selection, hit testing and
 *   collaboration reconcile are keyed by element id as well.
 * - **Ungroup strands them in the wrong store.** Edits route by id prefix
 *   (`master-` / `layout-` = the template store), so a promoted nested group
 *   whose descendants kept plain ids has its inside silently edited into the
 *   slide store and lost on save.
 */
export { reassignDescendantIds };
/**
 * Snapshot a copied/cut element into the in-memory clipboard payload.
 * Deep-clones so later canvas edits never mutate the clipboard content.
 */
export declare function buildElementClipboardPayload(element: PptxElement, isTemplate: boolean): ElementClipboardPayload;
/**
 * Produce the clone inserted by paste/duplicate: a deep copy with a fresh
 * (template-prefix aware) id and the standard cascade offset applied.
 *
 * Every element INSIDE a pasted group is re-ided too (see
 * {@link reassignDescendantIds}); only the root used to be, which put a
 * duplicate of every grouped shape's id on the slide.
 */
export declare function cloneElementForPaste(element: PptxElement, options?: PasteCloneOptions): PptxElement;
/** Clone every element in decoded clipboard data for insertion (fresh ids + offset). */
export declare function prepareElementsForPaste(data: ElementClipboardData, options?: PasteCloneOptions): PptxElement[];
/**
 * Serialize elements to the marked, versioned JSON clipboard string.
 * `Uint8Array` fields anywhere in the element tree (embedded workbooks, raw
 * part bytes) are base64-tagged so they survive the text round trip.
 */
export declare function serializeElementClipboard(elements: PptxElement[], isTemplate?: boolean): string;
/**
 * Decode a clipboard string produced by {@link serializeElementClipboard}.
 * Returns `null` for anything else (foreign clipboard text, malformed JSON,
 * wrong marker/version, or structurally invalid elements), so callers can fall
 * back to their plain-text paste path.
 */
export declare function deserializeElementClipboard(text: string): ElementClipboardData | null;
//# sourceMappingURL=element-clipboard.d.ts.map