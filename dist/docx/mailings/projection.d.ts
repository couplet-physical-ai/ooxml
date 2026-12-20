import type { DocumentModel } from 'ooxml-core/docx';
import type { EditorCore } from '../editor-core.js';
/** The paginated preview and print share the template's media, never its editing view. */
export declare class MailingsProjection {
    private readonly core;
    private layout;
    private preview;
    private scroll;
    private status;
    constructor(core: EditorCore);
    show(model: DocumentModel, record: number, count: number, skipped: boolean): void;
    stop(): void;
    print(model: DocumentModel): void;
    private mount;
    private unmount;
}
