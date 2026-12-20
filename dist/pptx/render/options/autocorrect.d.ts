import type { ViewerProofingOptions } from './viewer-options.js';
/**
 * Apply every enabled AutoCorrect rule to a run of text. `lead` is the text that
 * precedes the run (default: none, so the run starts a sentence); it only decides
 * quote direction and whether the run's first letter starts a sentence.
 */
export declare function applyAutoCorrect(text: string, proofing: ViewerProofingOptions, lead?: string): string;
/**
 * AutoCorrect only what was typed in this edit. `previous` is the text before the
 * edit and `text` the committed text; the range that differs (grown to whole
 * words, like the word being completed) is corrected with the text before it as
 * context, and everything else is left exactly as it was, so a URL or a
 * collaborator's words are never rewritten. Without `previous` the whole text is
 * treated as typed.
 */
export declare function applyAutoCorrectToEdit(text: string, previous: string | undefined, proofing: ViewerProofingOptions): string;
//# sourceMappingURL=autocorrect.d.ts.map