import type { Command } from 'ooxml-core/xlsx/ui';
import type { EditorContext } from 'ooxml-core/xlsx/ui';
import type { FileCommand } from './events.js';
export interface ShellCommandHandlers {
    fileCommand(command: FileCommand): void;
    openBackstage(page: 'info' | 'saveAs' | 'options' | 'new' | 'share'): void;
    /** File > Info > Protect Workbook: asks for the password Excel saves are encrypted with. */
    encrypt(): void;
    showShortcuts(): void;
    formulaBarShown(): boolean;
    setFormulaBarShown(shown: boolean): void;
}
/** The next visible sheet from the active one in `step` direction, or undefined at the end. */
export declare function adjacentSheet(ctx: EditorContext, step: 1 | -1): number | undefined;
export declare function shellCommands(handlers: ShellCommandHandlers): Command[];
