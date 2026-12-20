/**
 * Runs the document's macros in the sandbox, with its declared Office object surface, shared
 * dialogs for MsgBox and InputBox, and an Immediate output sink for Debug.Print.
 */
import type { VbaHostProduct, VbaProjectModel } from 'ooxml-core/vba';
import { type VbaLoadResult, type VbaEvaluation, type VbaDebugSettings, type VbaPauseHandler, type BasicVbaProject, type VbaOfficeHost, type VbaWorkbookEvent, type VbaWorksheetEvent, type VbaRunLimits, type VbaRunResult, type VbaWorkerChannel } from 'ooxml-core/vba/run';
import { type RunFormAction } from './forms.js';
export interface VbaRunBridgeOptions {
    readonly product: VbaHostProduct;
    /** Where MsgBox and InputBox mount. */
    readonly dialogHost: () => Node | null;
    readonly locale: () => string;
    /** The default title of MsgBox and InputBox (`Microsoft Excel`). */
    readonly appName: string;
    readonly debug: (text: string) => void;
    readonly onPause?: VbaPauseHandler;
    readonly runForm?: RunFormAction;
    readonly start?: () => VbaWorkerChannel | Promise<VbaWorkerChannel>;
    readonly limits?: Partial<VbaRunLimits>;
    readonly officeHost?: (signal: AbortSignal, basic?: boolean) => VbaOfficeHost | Promise<VbaOfficeHost>;
}
/** One runner for one document's session, loading the project again whenever it changed. */
export declare class VbaRunBridge {
    #private;
    constructor(options: VbaRunBridgeOptions);
    get busy(): boolean;
    /** Loads the project when it changed since the last load; returns the load's diagnostics. */
    load(project: VbaProjectModel | BasicVbaProject, revision: number): Promise<VbaLoadResult | null>;
    acceptsWorksheetEvent(revision: number, kind: VbaWorksheetEvent['kind']): boolean;
    worksheetEvent(action: VbaWorksheetEvent): Promise<VbaRunResult | undefined>;
    workbookEvent(action: VbaWorkbookEvent): Promise<(VbaRunResult & {
        readonly args: readonly import("ooxml-core/vba/run").VbaWireValue[];
    }) | undefined>;
    run(name: string, debug?: VbaDebugSettings): Promise<VbaRunResult>;
    pause(): boolean;
    /** Reads copies of a paused frame's variables; undefined when the run is not paused. */
    evaluate(code: readonly string[], frame: number): Promise<readonly VbaEvaluation[] | undefined>;
    /** Prints in a paused frame, as `evaluate` reads it. */
    print(code: string, frame: number): Promise<VbaEvaluation | undefined>;
    fireEvent(module: string, event: string): Promise<VbaRunResult>;
    immediate(code: string): Promise<VbaRunResult>;
    reset(): Promise<void>;
    cancel(): void;
    dispose(): void;
}
