import type { DocumentSaveProgress } from 'ooxml-core/embedding';
/** The English texts of a save in progress; `{percent}` is replaced with a whole number. */
export declare const SAVE_PROGRESS_TEXT: {
    /** Before any fragment is confirmed; most files upload in one request, so this is common. */
    readonly uploadingStart: 'Saving…';
    readonly uploading: 'Saving… {percent}%';
    readonly checking: 'Checking for changes…';
    readonly downloading: 'Getting the latest version… {percent}%';
    readonly downloadingUnknown: 'Getting the latest version…';
    readonly merging: 'Combining edits…';
};
/**
 * The status text for one step of a save (`DocumentSaveMeta.onProgress`), the same in every
 * product. `t` translates the English text before `{percent}` is filled in, so a dictionary keeps
 * the placeholder where its language wants it.
 */
export declare function saveProgressLabel(progress: DocumentSaveProgress, t?: (text: string) => string): string;
/**
 * Whether a new step is worth announcing to assistive technology: a change of phase, or 10 more
 * percent of the same transfer. Visible text can update on every step; a live region should not.
 */
export declare function saveProgressStepChanged(previous: DocumentSaveProgress | undefined, next: DocumentSaveProgress): boolean;
