import type { EditorCore } from '../editor-core.js';
import { type MailingsCommand, type MailingsState } from '../mailings-ribbon.js';
export declare class MailingsController {
    private readonly core;
    private source;
    private selection;
    private recipients;
    private record;
    private preview;
    private highlight;
    private busy;
    private epoch;
    private dialog;
    private readonly projection;
    constructor(core: EditorCore);
    get state(): MailingsState;
    disconnect(): void;
    stopPreview(): void;
    /** The ribbon control that ran the current command, which its dialogs give focus back to. */
    private opener;
    run(key: MailingsCommand, opener?: HTMLElement): void;
    private openEnvelope;
    private openLabelSheet;
    private start;
    private select;
    private applySettings;
    private showRecord;
    private withinLimit;
    private operation;
    private message;
    /** A dialog over the open one (Label Details over Labels); closing it leaves that one open. */
    private nested;
    private show;
}
