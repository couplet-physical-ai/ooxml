import type { EditorCore } from './editor-core.js';
import { type ReadAloudIssue, type ReadAloudStart } from './read-aloud.js';
/**
 * Host options for Read Aloud. Playback always stops when the document is replaced or reloaded and
 * when the editor unmounts; this only decides what an ordinary edit does.
 */
export interface ReadAloudOptions {
    /**
     * Stop playback when the document is edited, locally or by a collaborator. Default false:
     * Microsoft's public Word documentation does not say that editing stops Read Aloud, so playback
     * carries on with the text it started with.
     */
    stopOnEdit?: boolean | undefined;
}
/**
 * One editor's Read Aloud: the playback it owns, and the last problem it ran into. The browser has
 * a single voice, so starting here takes it over from another editor, and this session lets go of
 * it when its document changes or the editor leaves the page.
 */
export declare class ReadAloudSession {
    private readonly core;
    private lastIssue;
    constructor(core: EditorCore);
    get playing(): boolean;
    /** The last problem, or `unsupported` while the browser has no speech synthesis. */
    get issue(): ReadAloudIssue | null;
    /** True when a request can play now: speech exists and a document is on screen. */
    get available(): boolean;
    /** Reads the selection, or the caret to the end, restarting if it is already reading. */
    start(): ReadAloudStart;
    /** Stops this editor's playback and clears its problem. Returns whether it was playing. */
    stop(): boolean;
    /** The document was edited: stops only when the host chose `readAloud.stopOnEdit`. */
    documentEdited(): void;
    /** Starts, or stops when already playing. Returns whether it is playing now. */
    toggle(): boolean;
    private report;
    private changed;
}
