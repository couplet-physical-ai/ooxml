/**
 * Limits on one assistant run: everything from a user message until the model
 * stops. Without them a model that keeps calling tools runs until the provider
 * or the bill stops it. Every connection kind goes through this one limiter.
 */
/** Per-run limits. Omitted fields use {@link DEFAULT_RUN_LIMITS}. */
export interface PptxAiRunLimits {
    /** Model requests in one run. */
    maxSteps?: number;
    /** Tool calls in one run. */
    maxToolCalls?: number;
    /** Wall-clock time for one run, in milliseconds. */
    maxRunMs?: number;
    /** How often one run may make the same call with the same input. */
    maxRepeatedToolCalls?: number;
}
export declare const DEFAULT_RUN_LIMITS: Required<PptxAiRunLimits>;
/** Which limit ended a run. */
export type PptxAiRunLimit = 'steps' | 'tool-calls' | 'time' | 'repeats';
/** How the latest model request of a run ended, in one vocabulary for every provider. */
export type PptxAiFinishReason = 'stop' | 'tool-calls' | 'length' | 'filtered' | 'cancelled' | 'error' | 'limit' | 'unknown';
export interface PptxAiRunFinish {
    reason: PptxAiFinishReason;
    /** Present when `reason` is `'limit'`. */
    limit?: PptxAiRunLimit;
}
/** Thrown instead of running a tool once the run is over its limits. */
export declare class RunLimitError extends Error {
    readonly limit: PptxAiRunLimit;
    constructor(limit: PptxAiRunLimit);
}
export declare class RunLimiter {
    private readonly now;
    private readonly limits;
    private steps;
    private toolCalls;
    private calls;
    private deadline;
    private hit;
    constructor(limits?: PptxAiRunLimits, now?: () => number);
    /** The limit that ended this run, if one did. */
    get tripped(): PptxAiRunLimit | undefined;
    get maxSteps(): number;
    /** Whether a run has begun. */
    get started(): boolean;
    /** Start counting a new run. */
    begin(): void;
    trip(limit: PptxAiRunLimit): void;
    /** Milliseconds left in this run. */
    remainingMs(): number;
    private checkTime;
    /** Count a model request. Returns false when the run may not make another one. */
    admitStep(): boolean;
    /** Count a tool call, or throw {@link RunLimitError}. Calls outside a run are not limited. */
    admitToolCall(name: string, input: unknown): void;
}
//# sourceMappingURL=run-limits.d.ts.map