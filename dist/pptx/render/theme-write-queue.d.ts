/**
 * One write queue per handler for its theme parts (`render/theme-history`).
 *
 * Each theme part write reads, edits and writes the part back, so the writes on one handler run one
 * after another ({@link queueThemeWrite}), and every save waits for the ones queued before it
 * ({@link settleThemeWrites}, which `saveDeckWithPassword` calls).
 *
 * @module render/theme-write-queue
 */
/**
 * Run `write` on `handler`'s theme parts after every write queued on it before. An undo landing
 * while a pick is still writing (or two undos in a row) waits for it instead of interleaving.
 * With nothing queued the write starts at once, exactly as an unqueued one would.
 */
export declare function queueThemeWrite<T>(handler: object, write: () => Promise<T>): Promise<T>;
/**
 * Resolves once every theme part write queued on `handler` so far has landed (or failed). A save
 * waits for this, or it writes a theme an undo or a pick is still replacing.
 */
export declare function settleThemeWrites(handler: object | null | undefined): Promise<void>;
//# sourceMappingURL=theme-write-queue.d.ts.map