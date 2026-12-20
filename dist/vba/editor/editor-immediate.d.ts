import type { VbaTranslate } from '../strings/index.js';
/** How many lines the Immediate window keeps, as the VBA editor does. */
export declare const IMMEDIATE_LINES = 200;
/** Longer output lines are cut here (with an ellipsis). */
export declare const IMMEDIATE_LINE_LENGTH = 1024;
export declare class ImmediateLog {
    private readonly root;
    /** The lines shown, oldest first (kept here too, so output before the first render is not lost). */
    private kept;
    private recalled;
    private recall;
    constructor(root: () => ParentNode | null);
    get lines(): readonly string[];
    private get log();
    /** Add output (or an echoed statement) at the end. */
    append(text: string, echo?: boolean): void;
    clear(): void;
    /** Draw the kept lines into a log element that was (re)created. */
    sync(): void;
    private node;
    /** The input line's keys: Enter sends a statement; Up and Down recall earlier ones. */
    onKey(event: KeyboardEvent, send: (text: string) => void): void;
}
/** The Immediate panel's content: the log and the input line (read-only with a reason). */
export declare function renderImmediate(t: VbaTranslate, disabledReason: string, onKey: (event: KeyboardEvent) => void): import("lit").TemplateResult<1>;
