import type { OfficeUiTitleBar } from './title-bar.js';
import type { OfficeTitleBarState } from './title-bar-types.js';
import type { OfficeOptionValues } from '../dialog/options-controls.js';
declare const QUICK_ACCESS_COMMANDS: readonly [{
    readonly id: 'save';
    readonly label: 'Save';
    readonly icon: 'save';
    readonly kind: 'file';
}, {
    readonly id: 'undo';
    readonly label: 'Undo';
    readonly icon: 'undo';
    readonly kind: 'history';
}, {
    readonly id: 'redo';
    readonly label: 'Redo';
    readonly icon: 'redo';
    readonly kind: 'history';
}, {
    readonly id: 'new';
    readonly label: 'New';
    readonly icon: 'plus';
    readonly kind: 'file';
}, {
    readonly id: 'open';
    readonly label: 'Open';
    readonly icon: 'folder';
    readonly kind: 'file';
}, {
    readonly id: 'print';
    readonly label: 'Print';
    readonly icon: 'print';
    readonly kind: 'file';
}];
type QuickAccessCommand = (typeof QUICK_ACCESS_COMMANDS)[number];
export declare const QUICK_ACCESS_DEFAULTS: {
    qatVisible: boolean;
    qatPosition: string;
    qatShowLabels: boolean;
    qatCommands: string;
};
export declare function createQuickAccessPreferences(doc: Document, product: 'docx' | 'xlsx', isHidden: (command: QuickAccessCommand) => boolean): {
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
    apply(draft: OfficeOptionValues, changed: readonly string[]): boolean;
};
export type QuickAccessPreferences = ReturnType<typeof createQuickAccessPreferences>;
/** The strip can sit in the document title bar or in its own row after the ribbon. */
export declare function createQuickAccessToolbar({ titleBar, preferences, run, }: {
    titleBar: OfficeUiTitleBar;
    preferences: QuickAccessPreferences;
    run(command: QuickAccessCommand): void;
}): {
    row: HTMLDivElement;
    render(t: (text: string) => string, stateFor: (command: QuickAccessCommand) => {
        disabled?: boolean;
        title?: string;
    }): OfficeTitleBarState['quickAccess'];
};
export {};
