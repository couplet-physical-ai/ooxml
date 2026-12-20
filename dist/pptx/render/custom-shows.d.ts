/**
 * custom-shows.ts: Immutable helpers and types for custom PowerPoint show lists.
 *
 * A "custom show" is a named subset of slides presented in a user-defined order.
 * Framework-agnostic: no React, Vue, or Angular imports. Shared across bindings.
 */
export interface CustomShow {
    id: string;
    name: string;
    slideIds: readonly string[];
}
/**
 * The next free show id. `p:custShow/@id` is an `xsd:unsignedInt` (and
 * `ppaction://customshow?id=N` names it), so ids are plain numbers, never UUIDs.
 */
export declare function generateCustomShowId(existing?: readonly {
    id: string;
}[]): string;
export declare function createCustomShow(name: string, slideIds: readonly string[], existing?: readonly {
    id: string;
}[]): CustomShow;
//# sourceMappingURL=custom-shows.d.ts.map