import type { EditorCore } from './editor-core.js';
import type { ReadAloudIssue, ReadAloudStart } from './read-aloud.js';
export type { ReadAloudIssue, ReadAloudStart };
/**
 * State and commands for a host's own Read Aloud control. It reads the selection, or the caret to
 * the end of the document, with the editor's own implementation, and works in a read-only
 * document (it never edits or dirties). Callbacks read the live editor and never move focus or
 * the selection.
 */
export declare function wordReadAloudProps(core: EditorCore): {
    /** A document is on screen and the browser can speak. */
    canReadAloud: boolean;
    /** This editor is reading now. Another editor reading leaves it false. */
    readingAloud: boolean;
    /**
     * Why Read Aloud is not or no longer playing: `unsupported` (no speech synthesis),
     * `empty` (nothing to read) or `error` (the voice failed). Null otherwise. The host words it.
     */
    readAloudIssue: ReadAloudIssue | null;
    /** Starts reading, taking the voice over from another editor. Says why nothing started. */
    onReadAloud: () => ReadAloudStart;
    /** Stops this editor's playback. Returns whether it was playing. */
    onStopReadAloud: () => boolean;
};
