/**
 * This tab's session id, or `null` when `sessionStorage` is unavailable (a
 * sandboxed iframe, or a browser with storage disabled).
 *
 * @param create Mint and persist an id when the tab does not have one yet.
 *   Reads pass `false` so a fresh tab never claims another tab's record.
 */
export declare function getSessionTabId(create?: boolean): string | null;
//# sourceMappingURL=session-tab.d.ts.map