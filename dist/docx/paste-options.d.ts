/**
 * Word's Paste Options: after a paste the editor remembers the pasted range and what the
 * clipboard held, so Keep Source Formatting, Merge Formatting and Keep Text Only can paste it
 * again in place, as one undoable change. Typing, or Escape, ends the offer, as in Word.
 */
import type { InlineImage, WordPasteMode } from 'ooxml-core/docx';
import { Slice } from 'prosemirror-model';
import { Plugin, PluginKey } from 'prosemirror-state';
import type { EditorView } from 'prosemirror-view';
export type PasteOption = WordPasteMode | 'text';
/** What the clipboard held for one paste. */
export interface PastePayload {
    html: string | null;
    text: string;
    pictures?: readonly (InlineImage | undefined)[];
}
export interface PastedRange {
    from: number;
    to: number;
    payload: PastePayload;
    option: PasteOption;
    /** The style of the paragraph the text was first pasted into, which Merge Formatting takes. */
    targetStyle: string;
}
/** Shared between the plugin's state and the commands that paste again. */
export declare class PasteController {
    /** The payload the next paste transaction comes from, captured before ProseMirror reads it. */
    payload: PastePayload | null;
    /** How the next paste is applied; `source` for an ordinary paste. */
    option: PasteOption;
    /** Set when pasting again: the first paste's destination style. */
    targetStyle: string | null;
}
export declare const pasteOptionsKey: PluginKey<PastedRange | null>;
/** A pasted slice as Merge Formatting pastes it into a paragraph styled `style`. */
export declare function mergeSlice(slice: Slice, style: string): Slice;
/** Tracks the last paste; `controller` is filled by the paste event and the clipboard commands. */
export declare function pasteOptionsPlugin(controller: PasteController): Plugin<PastedRange | null>;
/** Pastes `payload` as `option` at the selection, recording it for Paste Options. */
export declare function pastePayload(view: EditorView, payload: PastePayload, option: PasteOption, targetStyle?: string | null): boolean;
/** The last paste, while its Paste Options are on offer. */
export declare const pastedRange: (view: EditorView) => PastedRange | null;
/** Pastes the last paste again as `option`, replacing it as one undoable change. */
export declare function applyPasteOption(view: EditorView, option: PasteOption): boolean;
/** Withdraws the offer (Escape). */
export declare function dismissPasteOptions(view: EditorView): boolean;
