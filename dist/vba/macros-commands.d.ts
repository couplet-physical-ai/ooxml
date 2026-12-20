/**
 * The Macros dialog's list of macros and its command column: Run, Step Into, Edit, Create, Delete,
 * Options... and Cancel. A command that is unavailable with a reason stays focusable
 * (`aria-disabled`) and announces the reason; one without a reason is simply disabled.
 *
 * @module vba/macros-commands
 */
import { type TemplateResult } from 'lit';
import { type VbaMacrosCommands } from './macros-model.js';
import type { VbaTranslate } from './strings/index.js';
import type { VbaMacroEntry } from './types.js';
export type MacrosCommand = 'run' | 'stepInto' | 'edit' | 'create' | 'delete' | 'options' | 'cancel';
/** The command buttons; `press` gets the command whose button was pressed while enabled. */
export declare function renderMacrosCommands(commands: VbaMacrosCommands, withOptions: boolean, t: VbaTranslate, press: (command: MacrosCommand) => void): TemplateResult;
/**
 * The listbox's options: the macro the name box names is selected (else the active row, the
 * first match while typing). A click picks a macro; a double click runs it.
 */
export declare function renderMacroList(shown: readonly VbaMacroEntry[], all: readonly VbaMacroEntry[], match: VbaMacroEntry | null, active: number, t: VbaTranslate, on: {
    pick(macro: VbaMacroEntry, index: number): void;
    run(): void;
}): TemplateResult;
