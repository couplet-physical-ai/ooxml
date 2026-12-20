import type { EditorView } from 'prosemirror-view';
import { type PendingMediaPart } from 'ooxml-core/docx';
import type { RibbonAction } from './ribbon-action.js';
import { type EditorLocale } from './localization.js';
import { type SmartArtDialog } from './smartart-dialog.js';
export interface SmartArtHost {
    view(): EditorView | undefined;
    /** The editable content width in CSS pixels; a new diagram is fitted to it. */
    contentWidth(): number;
    stage(partName: string, part: PendingMediaPart): void;
    reportError(error: Error): void;
    refresh(): void;
}
export declare class SmartArtController {
    private readonly host;
    readonly dialog: SmartArtDialog;
    private readonly text;
    private locale;
    /** Whether the last pane edit came from a ribbon command (focus returns to the document). */
    private refocus;
    /**
     * `placed` holds the text pane and dialog elements the editor mounted before this module loaded
     * (`smartart-slot.ts`); the controller adopts them instead of creating its own.
     */
    constructor(host: SmartArtHost, placed?: {
        pane?: HTMLElement;
        dialog?: HTMLElement;
    });
    get pane(): HTMLElement;
    get textPaneOpen(): boolean;
    /** Handles the SmartArt actions; returns false for everything else. */
    handle(action: RibbonAction): boolean;
    private run;
    private definitions;
    private insert;
    private relayout;
    /** Shows the text pane for the selected diagram while it is open. */
    sync(): void;
    setLocale(locale: EditorLocale): void;
    /** A new document: no current node, and the text pane closed. */
    reset(): void;
}
