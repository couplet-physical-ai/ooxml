/**
 * format-helpers.ts: framework-agnostic date / timestamp display formatters
 * shared by the React, Vue, and Angular bindings.
 *
 * - `formatIsoDate`: a (possibly absent / invalid) ISO string for the document
 *   properties dialogs. Returns the no-value marker for missing values and
 *   echoes the raw string for unparseable ones.
 * - `formatVersionTimestamp`: an epoch-ms timestamp as a short "Jun 25, 02:14"
 *   style label for the version-history panels.
 * - `formatRelativeTime`: an epoch-ms timestamp as a coarse "5m ago" relative
 *   label.
 *
 * `toLocaleString` is locale-aware (passes `undefined` locale so the host
 * default is used). `Date.now()` is read inside `formatRelativeTime` at call
 * time, never at module eval.
 */
/**
 * Format a (possibly absent or invalid) ISO timestamp for display. Returns the
 * no-value marker for missing values and echoes the raw string when it cannot
 * be parsed into a date.
 */
export declare function formatIsoDate(value: string | undefined): string;
/**
 * Format an epoch-ms timestamp as a short month / day / time label, e.g.
 * "Jun 25, 02:14", for the version-history panels.
 */
export declare function formatVersionTimestamp(ts: number): string;
/**
 * Format an epoch-ms timestamp as a coarse relative label ("Just now", "5m
 * ago", "3h ago", "2d ago").
 */
export declare function formatRelativeTime(ts: number): string;
//# sourceMappingURL=format-helpers.d.ts.map