/** The prefix of a command the title bar runs on the ribbon itself. */
export declare const RIBBON_SEARCH_COMMAND_PREFIX = "ribbon:";
/** The fields of a search entry this module fills (see `CommandSearchEntry`). */
export interface RibbonSearchEntry {
    labelKey: string;
    /** English catalogue label, shown when `labelKey` has no translation. */
    label: string;
    command: string;
    /** The tab and group, `[tab label key, English group label]`. */
    location: readonly [tabKey: string, group: string];
    keywords: readonly string[];
}
/**
 * Words people type for a command, keyed by control id (and by the shared command ids of the
 * curated entries). English search aids only: they are matched, never shown.
 */
export declare const COMMAND_SEARCH_KEYWORDS: Readonly<Record<string, readonly string[]>>;
/** Query words that should also find their synonyms (`picture` finds "Insert Image"). */
export declare const COMMAND_SEARCH_SYNONYMS: Readonly<Record<string, readonly string[]>>;
/** Every command on the fixed ribbon tabs, in ribbon order. */
export declare const RIBBON_COMMAND_SEARCH_ENTRIES: readonly RibbonSearchEntry[];
//# sourceMappingURL=command-search-ribbon.d.ts.map