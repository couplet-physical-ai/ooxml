import { type DocumentModel, type ThemeCatalog } from 'ooxml-core/docx';
import type { EditorView } from 'prosemirror-view';
import type { FormatDialog } from './font-dialog.js';
import type { EditorLocale } from './localization.js';
import type { WatermarkHost } from './watermark-dialog.js';
import type { PageBordersHost } from './page-borders-dialog.js';
import type { PageSetupHost } from './page-setup-dialog.js';
import type { ZoomHost } from './zoom-dialog.js';
import type { LineNumberHost } from './line-number-dialog.js';
import type { ConvertNotesHost } from './convert-notes-dialog.js';
import type { ColumnsHost } from './columns-dialog.js';
import { type RestrictEditingHost } from './restrict-editing-pane.js';
import type { DocumentInspectorHost } from './document-inspector-dialog.js';
export type FormatDialogKind = 'font' | 'paragraph' | 'bookmark' | 'pageSetup' | 'caption' | 'crossReference' | 'zoom' | 'borders' | 'tableProperties' | 'splitCells' | 'deleteCells' | 'insertCells' | 'lineNumbers' | 'textBox' | 'contentControl' | 'equation' | 'shapeText' | 'pageBorders' | 'watermark' | 'dropCap' | 'convertNotes' | 'columns' | 'multilevelList' | 'tracking' | 'restrictEditing' | 'insertChart' | 'changeChartType' | 'chartData' | 'pasteSpecial' | 'inspectDocument';
export interface FormatDialogsHost {
    view(): EditorView | undefined;
    reportError?(error: Error): void;
    /** Header/footer edits use the main document's history; notes use their own. */
    historyView?(): EditorView | undefined;
    /** Recording preferences always belong to the main document, including while editing a story. */
    reviewView?(): EditorView | undefined;
    model(): DocumentModel;
    canDefineList?(): boolean;
    /** Page Setup edits the section holding the selection. */
    pageSetup?: Omit<PageSetupHost, 'restoreFocus'>;
    /** View > Zoom: the current zoom and how to change it. */
    zoom?: Omit<ZoomHost, 'restoreFocus'>;
    lineNumbers?: Omit<LineNumberHost, 'restoreFocus'>;
    pageBorders?: Omit<PageBordersHost, 'restoreFocus'>;
    watermark?: Omit<WatermarkHost, 'restoreFocus'>;
    columns?: Omit<ColumnsHost, 'restoreFocus'>;
    /** References > Footnotes > Convert Notes. */
    convertNotes?: Omit<ConvertNotesHost, 'restoreFocus'>;
    /** Review > Restrict Editing: the document's protection and how to change it. */
    restrictEditing?: Omit<RestrictEditingHost, 'view'>;
    /** File > Info > Inspect Document: removing what the inspector finds. */
    inspector?: Omit<DocumentInspectorHost, 'model' | 'restoreFocus'>;
    /** The document theme, for chart previews. */
    theme?(): ThemeCatalog | undefined;
    /** The host's font names for the Font dialog (`customization.fontFamilies`); none: Word's. */
    fontFamilies?(): readonly string[] | undefined;
}
/** The Font and Paragraph dialogs opened from the ribbon's group launchers. */
export declare class FormatDialogs {
    private readonly host;
    private readonly dialogs;
    constructor(host: FormatDialogsHost);
    /** The Restrict Editing pane docks beside the page; the shell mounts it, not the frame. */
    get restrictEditingPane(): HTMLElement;
    get elements(): HTMLElement[];
    get list(): FormatDialog[];
    /** Opens `kind`, closing the other one first. */
    open(requested: FormatDialogKind, opener?: HTMLElement): void;
    closeAll(): void;
    setLocale(locale: EditorLocale): void;
}
