/**
 * Builds the shadow-DOM shell once: title bar, ribbon, formula bar row, grid, sheet tabs, status
 * bar, backstage, shortcut help and toasts; installs the commands and mounts the grid modules.
 * Mirrors docx-viewer's editor-shell.ts.
 */
import { type Backstage } from './backstage/index.js';
import type { EditorCore } from './editor-core.js';
import { type FileChrome } from './editor-files.js';
import { type FileCommand } from './events.js';
import { type Ribbon } from './ribbon/ribbon.js';
import { type SaveState, type TitleBar } from './title-bar.js';
import { type ShareDialogController } from '../dialog/share-controller.js';
/** Element properties the shell's options and customize pages change. */
export interface ShellElement extends HTMLElement {
    locale: string;
    theme: 'light' | 'dark' | 'auto';
    authorName: string;
    readOnly: boolean;
    showFormulaBar: boolean;
    hiddenActions: string[];
}
export interface Shell {
    readonly ribbon: Ribbon;
    readonly titleBar: TitleBar;
    readonly backstage: Backstage;
    readonly chrome: FileChrome;
    saveState(): SaveState;
    fileCommand(command: FileCommand, fileName?: string): Promise<void>;
    /** The Share dialog (Share button, File > Share, `element.share()`). */
    readonly share: ShareDialogController;
}
export declare function buildShell(core: EditorCore): Shell;
