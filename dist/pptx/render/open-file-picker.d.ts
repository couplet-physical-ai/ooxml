/**
 * open-file-picker: framework-agnostic helper that opens the native file
 * picker and resolves the chosen file. Every binding's File > Open action wires
 * its built-in picker through here so the accepted extensions and the
 * pick-to-ArrayBuffer flow stay identical across all five bindings.
 *
 * The accepted-extension list itself lives in `./presentation-file-kinds`,
 * alongside the matching drop-target predicate, so a picker and a drop zone
 * cannot disagree about what is loadable.
 */
export interface OpenFilePickerOptions {
    /** Comma-separated `accept` list. Defaults to {@link PPTX_OPEN_ACCEPT}. */
    accept?: string;
}
/**
 * Opens a transient `<input type="file">` and resolves with the selected
 * `File`, or `null` when the user cancels (or when there is no DOM, e.g. SSR).
 */
export declare function openFilePicker(options?: OpenFilePickerOptions): Promise<File | null>;
/**
 * Opens the picker and reads the chosen file into an `ArrayBuffer` ready to hand
 * to the loader. Resolves `null` when the user cancels.
 *
 * The picked deck is also remembered for this browser tab (see
 * `./session-restore`). Every binding's File > Open swaps the deck INSIDE the
 * viewer without telling the host, so without this a host that restores on load
 * would reopen the deck it handed in rather than the one the user picked.
 */
export declare function openPptxFile(options?: OpenFilePickerOptions): Promise<{
    file: File;
    buffer: ArrayBuffer;
} | null>;
//# sourceMappingURL=open-file-picker.d.ts.map