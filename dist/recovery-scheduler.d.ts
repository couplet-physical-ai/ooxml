export interface RecoveryTimers {
    set(handler: () => void, delayMs: number): unknown;
    clear(id: unknown): void;
}
/** Timer ownership and serialized recovery writes; products own cadence and snapshot policy. */
export declare function createRecoveryScheduler(options: {
    tick(): void;
    timers?: RecoveryTimers;
    /** True only when injected timers.set already repeats (for example, setInterval). */
    repeating?: boolean;
}): {
    clear: () => void;
    arm(delayMs: number): void;
    /** Re-read live product state only once earlier writes have completed. */
    run<T>(write: () => Promise<T>): Promise<T | undefined>;
    dispose(): void;
};
