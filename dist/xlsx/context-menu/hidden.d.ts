import type { MenuEntry } from 'ooxml-core/xlsx/ui';
/** The command id a menu entry corresponds to, when it has one (the id `hiddenActions` uses). */
export declare function menuEntryCommand(entry: MenuEntry): string | undefined;
/**
 * The entries the host lets the user see, by the shared rule of `withoutHiddenEntries`: a hidden
 * entry's separator moves to the next kept entry, and none is left at the top, so hiding entries
 * never merges two groups or leaves a separator next to another one.
 */
export declare function visibleMenuEntries(entries: readonly MenuEntry[], isHidden: (command: string) => boolean): MenuEntry[];
