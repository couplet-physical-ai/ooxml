/**
 * Command-search data for the PowerPoint-style "Tell me what you want to do"
 * search bar. Provides searchable command entries grouped by category, each
 * mapping a label translation key to a command identifier that bindings can
 * dispatch.
 */
export interface CommandSearchEntry {
    /** Translation key for the display label. */
    labelKey: string;
    /** Label shown when `labelKey` has no translation (the ribbon catalogue's English label). */
    label?: string;
    /** Where the command sits on the ribbon: `[tab label key, English group label]`. */
    location?: readonly [tabKey: string, group: string];
    /** English search terms matched as well as the label, never shown. */
    keywords?: readonly string[];
    /** Command identifier dispatched to the host binding. */
    command: string;
    /** Optional icon hint (binding resolves to framework icon component). */
    icon?: string;
    /** Category grouping key; hosts with their own short list may omit it. */
    category?: 'format' | 'insert' | 'view' | 'slideShow' | 'design' | 'arrange';
}
/**
 * The hand-picked commands, routed by each binding's own dispatcher. They come first in
 * {@link COMMAND_SEARCH_ENTRIES}, ahead of the ribbon catalogue.
 */
export declare const CURATED_COMMAND_SEARCH_ENTRIES: readonly CommandSearchEntry[];
/**
 * Static catalogue of searchable commands: the hand-picked ones, then every command on the
 * fixed ribbon tabs (`ribbon:<control id>`, run by the shared title bar on the ribbon itself).
 */
export declare const COMMAND_SEARCH_ENTRIES: readonly CommandSearchEntry[];
/** The most results the search list shows, as PowerPoint's Tell me does. */
export declare const COMMAND_SEARCH_LIMIT = 10;
/** The text a search entry shows: its translation, or the catalogue label when it has none. */
export declare function commandSearchLabel(entry: CommandSearchEntry, resolveLabel: (key: string) => string): string;
/**
 * Filter the command catalogue by a search query. Every word of the query must appear in the
 * resolved label, the command's search terms or the tab and group it sits in (with synonyms:
 * "picture" finds "Insert Image"); exact and leading label matches rank first, a label found
 * twice is shown once, and at most `limit` results come back. The `resolveLabel` callback is
 * provided by the binding to translate the key into the current locale's text.
 */
export declare function filterCommands(query: string, resolveLabel: (key: string) => string, entries?: readonly CommandSearchEntry[], limit?: number): CommandSearchEntry[];
//# sourceMappingURL=command-search.d.ts.map