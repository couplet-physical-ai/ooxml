/**
 * `customization.forceTrackChanges`: Track Changes stays on, as under Word's tracked-changes
 * protection (`w:edit="trackedChanges"`), but without that protection's other rules: changes can
 * still be accepted and rejected (as `review` and `customization.revisions` allow). Turning it on
 * records formatting too, the way Word does when it enforces tracked changes.
 */
import type { DocumentModel } from 'ooxml-core/docx';
import { Plugin } from 'prosemirror-state';
import type { EditorView } from 'prosemirror-view';
/** `model` with Track Changes and formatting tracking on (the same object when they already are). */
export declare function withForcedTracking(model: DocumentModel): DocumentModel;
/**
 * The model to save: with `restoreOnSave`, the tracking settings `opened` holds (the document's own,
 * as opened) instead of the forced ones; the recorded changes stay.
 */
export declare function savedTracking(model: DocumentModel, restore: boolean, opened: Pick<DocumentModel, 'trackChanges' | 'trackFormatting'>): DocumentModel;
/**
 * Refuses local transactions that turn Track Changes or formatting tracking off while it is
 * forced, whatever runs them (the ribbon, Tracking Options, undo, a host script). A room's
 * settings changed by another peer still reach this editor, so it stays in step with the room;
 * it keeps recording anyway (`EditorCore.recordsChanges` and the formatting predicate of
 * `trackChangesPlugin`).
 */
export declare function forcedTrackingPlugin(isForced: () => boolean): Plugin;
/** Turns recording on in an open document when the customisation starts forcing it. */
export declare function enforceTracking(view: EditorView): void;
/** While forced, Review > Track Changes shows pressed and disabled, Tracking Options disabled. */
export declare function syncForcedTrackingControls(toolbar: HTMLElement, forced: boolean): void;
