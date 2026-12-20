import type { EditorView } from 'prosemirror-view';
/** Whether the browser can speak text; Read Aloud is unavailable (not faked) without it. */
export declare function readAloudAvailable(): boolean;
/** What Word's Read Aloud reads: the selection, or everything from the caret to the end. */
export declare function textToRead(view: EditorView): string;
/** Why a Read Aloud request did not play, or that the voice failed while playing. */
export type ReadAloudIssue = 'unsupported' | 'empty' | 'error';
/** The result of a start request. */
export type ReadAloudStart = 'started' | ReadAloudIssue;
/** Whether `owner` (or, without one, anybody) is reading right now. */
export declare function isReadingAloud(owner?: object): boolean;
/** Stops the playback `owner` started, if it is the one playing. Returns whether it stopped one. */
export declare function stopReadAloud(owner?: object): boolean;
/**
 * Reads `text` for `owner`. Starting while another owner is reading takes the voice over: that
 * owner is told it stopped. Returns why nothing started (`unsupported`, `empty`, `error`) or
 * `started`. `onChange` fires when playback starts and ends; `onError` when the voice fails.
 */
export declare function startReadAloud(owner: object, text: string, onChange: (speaking: boolean) => void, onError?: (issue: ReadAloudIssue) => void): ReadAloudStart;
/**
 * Starts reading `text` with the browser's voice, or stops when it is already reading. Returns
 * whether speech is now playing. `onChange` fires when it ends by itself.
 */
export declare function toggleReadAloud(text: string, onChange: (speaking: boolean) => void): boolean;
