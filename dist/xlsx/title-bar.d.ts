import type { FileCommand } from './events.js';
import type { EditorContext } from 'ooxml-core/xlsx/ui';
import { type TellMeHandlers } from 'ooxml-core/xlsx/ui';
import type { XlsxCollaborationState } from './collaboration-types.js';
export type SaveState = 'saved' | 'dirty' | 'saving' | 'saved-local';
export interface TitleBarHandlers extends TellMeHandlers {
    fileCommand(command: FileCommand): void;
    /** Commands Tell me leaves out because their only ribbon tab is one the host removed. */
    searchHidden?(): ReadonlySet<string>;
    /** Sharing state for the presence stack; absent hides it. */
    collaboration?(): XlsxCollaborationState;
}
export interface TitleBar {
    readonly element: HTMLElement;
    readonly quickAccessRow: HTMLElement;
    setFileName(name: string): void;
    /** `detail` replaces the state's text while saving (the progress of an upload). */
    setSaveState(state: SaveState, detail?: string): void;
    /** Re-reads undo/redo and the people in a shared session. */
    refresh(): void;
    relocalize(): void;
    focusTellMe(): void;
}
export declare function createTitleBar(ctx: EditorContext, handlers: TitleBarHandlers, preferences?: {
    readonly values: {
        qatVisible: boolean;
        qatPosition: string;
        qatShowLabels: boolean;
        qatCommands: string;
    };
    commands: () => ({
        readonly id: 'save';
        readonly label: 'Save';
        readonly icon: 'save';
        readonly kind: 'file';
    } | {
        readonly id: 'undo';
        readonly label: 'Undo';
        readonly icon: 'undo';
        readonly kind: 'history';
    } | {
        readonly id: 'redo';
        readonly label: 'Redo';
        readonly icon: 'redo';
        readonly kind: 'history';
    } | {
        readonly id: 'new';
        readonly label: 'New';
        readonly icon: 'plus';
        readonly kind: 'file';
    } | {
        readonly id: 'open';
        readonly label: 'Open';
        readonly icon: 'folder';
        readonly kind: 'file';
    } | {
        readonly id: 'print';
        readonly label: 'Print';
        readonly icon: 'print';
        readonly kind: 'file';
    })[];
    apply(draft: import("../index.js").OfficeOptionValues, changed: readonly string[]): boolean;
}): TitleBar;
