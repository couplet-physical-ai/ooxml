/**
 * Word's field commands on the body: Update Field (F9), Toggle Field Codes (Shift+F9 for the
 * selected fields, Alt+F9 for all), Lock Fields (Ctrl+F11), Unlock Fields (Ctrl+Shift+F11) and
 * Unlink Fields (Ctrl+Shift+F9). A field showing its code draws `{ PAGE \* MERGEFORMAT }` in place
 * of its result, here and on the Print Layout pages; that is a view setting, never saved.
 */
import { type EditorField } from 'ooxml-core/docx/ui';
import { type FieldCodeDisplay } from 'ooxml-core/docx/layout';
import { Plugin, PluginKey, type EditorState } from 'prosemirror-state';
import { DecorationSet, type EditorView } from 'prosemirror-view';
/** Which fields show their codes: all of them (Alt+F9), with those toggled one by one inverted. */
interface FieldCodeState {
    all: boolean;
    /** The starts of the fields Shift+F9 toggled, mapped through every edit. */
    toggled: readonly number[];
    decorations: DecorationSet;
    /** Counts the toggles, so a view can tell when what shows changed. */
    version: number;
}
export declare const fieldCodesKey: PluginKey<FieldCodeState>;
/** The fields of the selection, as Word's field commands take them. */
export declare function selectedFields(state: EditorState): EditorField[];
/**
 * Toggle Field Codes: with `all` (Alt+F9), every field shows its code or every field its result;
 * else (Shift+F9) the fields of the selection switch between their code and their result.
 */
export declare function toggleFieldCodes(view: EditorView, all: boolean): boolean;
/** The fields showing their codes, keyed for the layout by paragraph and source offset. */
export declare function fieldCodeDisplay(state: EditorState | undefined): FieldCodeDisplay | undefined;
/** Lock Fields (Ctrl+F11) or Unlock Fields (Ctrl+Shift+F11) for the selection's fields. */
export declare function lockSelectedFields(view: EditorView, locked: boolean): boolean;
/** Unlink Fields (Ctrl+Shift+F9): the selection's fields become their results, as plain text. */
export declare function unlinkSelectedFields(view: EditorView): boolean;
/** What the field keys need from the editor. */
export interface FieldCommandHost {
    /** Update Field for `fields`, or for the whole body when undefined. */
    update(view: EditorView, fields?: readonly EditorField[]): void;
    /** The Print Layout pages draw again, as when a field's code shows or hides. */
    relayout(): void;
}
/** The field keys and the drawing of field codes, for the body editor. */
export declare function fieldPlugins(host: FieldCommandHost): Plugin[];
export {};
