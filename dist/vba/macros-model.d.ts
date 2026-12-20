import type { VbaTranslate } from './strings/index.js';
import type { VbaMacroEntry, VbaMacrosModel } from './types.js';
/** A macro name VBA accepts: an identifier of at most 255 characters, not a reserved word. */
export declare function isVbaMacroName(name: string): boolean;
/**
 * A module name VBA accepts: an identifier of at most 31 characters, not a reserved word and not
 * the name of the project it is in (`project`, compared without case).
 */
export declare function isVbaModuleName(name: string, project?: string): boolean;
/** A shortcut key Excel's Macro Options accepts: empty, or one letter. */
export declare function isVbaShortcut(key: string): boolean;
/** The macros in the order Office lists them: by name, then by qualified name, ignoring case. */
export declare function sortMacros(macros: readonly VbaMacroEntry[]): VbaMacroEntry[];
/** What the list shows for `macro`: its name, or its qualified name when another has that name. */
export declare function macroLabel(macro: VbaMacroEntry, macros: readonly VbaMacroEntry[]): string;
/** The macros whose name (or qualified name) starts with `typed`, case-insensitively; all when empty. */
export declare function filterMacros(macros: readonly VbaMacroEntry[], typed: string): readonly VbaMacroEntry[];
/**
 * The macro `typed` names (case-insensitive), or null. `picked`, the entry the user chose in the
 * list, wins while the text still names it, so of two macros called `Foo` the chosen one is meant;
 * otherwise a qualified name (`Module2.Foo`) wins over a plain one.
 */
export declare function matchMacro(macros: readonly VbaMacroEntry[], typed: string, picked?: VbaMacroEntry | null): VbaMacroEntry | null;
/** A command's state: `enabled`, or disabled with an optional reason to show and announce. */
export interface VbaCommandState {
    enabled: boolean;
    reason?: string;
}
export interface VbaMacrosCommands {
    run: VbaCommandState;
    stepInto: VbaCommandState;
    edit: VbaCommandState;
    create: VbaCommandState;
    delete: VbaCommandState;
    options: VbaCommandState;
}
/** Each command's state for the typed name (and the entry picked in the list, if any). */
export declare function macrosCommands(model: VbaMacrosModel, typed: string, t: VbaTranslate, picked?: VbaMacroEntry | null): VbaMacrosCommands;
