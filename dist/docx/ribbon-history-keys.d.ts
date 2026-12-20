/** Whether a key press is Undo or Redo, and which. */
export declare function historyKey(event: KeyboardEvent): 'undo' | 'redo' | undefined;
/** Whether the key goes to something that edits text of its own (a box, a list, an editor). */
export declare function editsOwnText(event: Event): boolean;
/** Runs the document's Undo and Redo for those keys pressed on the ribbon. */
export declare function attachRibbonHistoryKeys(ribbon: HTMLElement, run: (key: 'undo' | 'redo') => void): void;
