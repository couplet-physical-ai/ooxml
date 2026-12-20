/**
 * Quick Access Toolbar command catalog and list-editing helpers, backing the
 * Options > Quick Access Toolbar pane and the title-bar QAT strip.
 *
 * Ids map onto actions every binding already exposes; each binding resolves
 * an id to its own icon + handler when rendering the strip.
 */
export interface QuickAccessCommandDefinition {
    id: string;
    labelKey: string;
    /** Logical icon name bindings map to their icon set. */
    icon: string;
}
export declare const QUICK_ACCESS_COMMAND_CATALOG: readonly QuickAccessCommandDefinition[];
export declare const DEFAULT_QUICK_ACCESS_COMMAND_IDS: readonly string[];
export declare function getQuickAccessCommand(id: string): QuickAccessCommandDefinition | undefined;
/**
 * The configured Quick Access commands a title bar must render BEYOND its
 * dedicated Save/Undo/Redo buttons, in configured order, unknown ids dropped.
 *
 * Every binding needs exactly this list and four of the five used to skip it
 * entirely, so their strips showed three buttons while the options model (and
 * Angular) said four. Deriving it here is what makes "the strip follows File >
 * Options" one decision instead of five.
 */
export declare function extraQuickAccessCommands(commandIds: readonly string[]): QuickAccessCommandDefinition[];
/** Commands not yet on the toolbar, in catalog order. */
export declare function availableQuickAccessCommands(commandIds: readonly string[]): QuickAccessCommandDefinition[];
export declare function addQuickAccessCommand(commandIds: readonly string[], id: string): string[];
export declare function removeQuickAccessCommand(commandIds: readonly string[], id: string): string[];
export declare function moveQuickAccessCommand(commandIds: readonly string[], id: string, direction: 'up' | 'down'): string[];
//# sourceMappingURL=quick-access.d.ts.map