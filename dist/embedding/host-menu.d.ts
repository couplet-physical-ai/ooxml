/**
 * Host context-menu commands (`contextMenu.extraCommands`) in the shared `OfficeMenuItem` model
 * of `<office-ui-context-menu>`: the host groups go above and below the built-in rows, and a
 * chosen host row runs its command. Word, Excel and Visio share this; PowerPoint keeps its own
 * menu entries on the same core helper (`withHostMenuCommands`).
 */
import { type HostMenuCommand } from 'ooxml-core/embedding';
import type { OfficeMenuItem } from '../menu/menu-model.js';
export interface HostMenuItems {
    /** The rows to draw: host groups around the built-in ones. */
    items: OfficeMenuItem[];
    /**
     * Runs host row `id` and returns true; false (doing nothing) for a built-in row, so the
     * product handles it. A disabled host row is claimed but never runs.
     */
    run(id: string): boolean;
}
/** The menu rows with the host commands for one opening of the menu, at `context`. */
export declare function withHostMenuItems<C>(items: readonly OfficeMenuItem[], commands: readonly HostMenuCommand<C>[] | null | undefined, context: C): HostMenuItems;
/**
 * Host commands in a self-managed `<office-ui-context-menu>` (one whose rows are
 * `office-ui-menu-item` children): call it just before the menu opens. It replaces the host rows
 * of the previous opening, puts the `top` group (and a separator) first and the `bottom` group
 * last, and runs a chosen host row's command with this opening's `context`.
 */
export declare function syncHostMenuChildren<C>(menu: HTMLElement, commands: readonly HostMenuCommand<C>[] | null | undefined, context: C): void;
/**
 * Hides the separators of a self-managed `<office-ui-context-menu>` that its hidden rows left
 * dangling, by the rule of `withoutHiddenEntries`: each kept row that starts a group shows one
 * separator before it, and none shows at the top, at the bottom or twice in a row. Call it after
 * rows were hidden or shown (and after `syncHostMenuChildren`).
 */
export declare function tidyMenuSeparators(menu: HTMLElement): void;
