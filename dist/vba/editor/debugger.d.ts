import type { VbaBreakpoint, VbaDebugCommand, VbaDebugFrame, VbaDebugPause, VbaDebugSettings, VbaEvaluation } from 'ooxml-core/vba/run';
/** The visible editor uses code lines. The worker sees hidden module headers too. */
type Headers = ReadonlyMap<string, number>;
type Update = (frame?: VbaDebugFrame) => void;
/** Reads a frame of the current pause; every answer is undefined once it is over. */
export interface FrameReader {
    evaluate(code: readonly string[], frame: number): Promise<readonly VbaEvaluation[] | undefined>;
    print(code: string, frame: number): Promise<VbaEvaluation | undefined>;
}
/** Most watches kept; one evaluation request holds as many. */
export declare const MAX_WATCHES = 64;
export declare const MAX_EXPRESSION = 1024;
/** VBA names ignore case; the text inside another expression may not. */
export declare const watchKey: (code: string) => string;
/** One editor's breakpoints, watches and suspended command. No live object references:
 * expressions are evaluated in the Worker, over copies of the selected frame. Only one snapshot exists at a time, and only while paused. */
export declare class EditorDebugger {
    #private;
    private readonly update;
    lastPoint: (VbaBreakpoint & {
        added: boolean;
    }) | undefined;
    constructor(update: Update);
    get running(): boolean;
    get snapshot(): VbaDebugPause | undefined;
    get frame(): number;
    get current(): VbaDebugFrame | undefined;
    get breakpoints(): readonly VbaBreakpoint[];
    get watches(): ReadonlyMap<string, string>;
    /** What a watch that is not itself a listed local came to; undefined until it is known. */
    result(key: string): VbaEvaluation | undefined;
    toggle(module: string, line: number): void;
    /** Pauses at a breakpoint only when `text` is True; blank text pauses every time. */
    setCondition(module: string, line: number, text: string): void;
    clearBreakpoints(module?: string): void;
    watch(name: string): void;
    /** Watches an expression, now or before a run. False when it is empty, too long or one too many. */
    addWatch(text: string): boolean;
    removeWatch(key: string): void;
    /** Prints Immediate code in the selected frame; resolves to what went wrong, if anything. */
    print(code: string): Promise<import("ooxml-core/vba/run").VbaEvaluationError | undefined>;
    select(index: number): void;
    start(headers: Headers, breakOnEntry: boolean): VbaDebugSettings;
    hold(data: VbaDebugPause, signal: AbortSignal, reader?: FrameReader): Promise<VbaDebugCommand>;
    resume(command: VbaDebugCommand): void;
    end(): void;
    reset(): void;
}
export type DebugAction = VbaDebugCommand | 'pause' | 'toggle' | 'condition' | 'clear';
/** Return a VBA command only for an unambiguous chord, leaving Alt+F8 to the document. */
export declare function debugKey(event: KeyboardEvent): DebugAction | undefined;
export {};
