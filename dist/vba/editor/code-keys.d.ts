/** What the keyboard needs from the pane. */
export interface CodeKeysHost {
    readonly area: HTMLTextAreaElement | null;
    readonly code: string;
    readonly offsets: readonly number[];
    readonly readOnly: boolean;
    replace(start: number, end: number, insert: string, select?: readonly [number, number]): void;
    undo(): void;
    redo(): void;
    openFind(replace: boolean): void;
    findStep(back: boolean): void;
    noteSelection(): void;
}
export declare class CodeKeys {
    private readonly host;
    /** Escape was pressed: the next Tab leaves the code instead of indenting. */
    private leaving;
    constructor(host: CodeKeysHost);
    private apply;
    keydown(event: KeyboardEvent): void;
    /** Undo and redo from the browser's own menu or gestures go through the pane's history. */
    beforeInput(event: InputEvent): void;
}
