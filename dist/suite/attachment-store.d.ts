export interface SuiteAttachment {
    id: string;
    name: string;
    mime: string;
    bytes: Uint8Array;
}
/** General file storage for chat attachments, independent of the Office document model. */
export declare class SuiteAttachmentStore {
    private readonly db;
    constructor(name?: string);
    create(name: string, mime: string, bytes: Uint8Array): Promise<SuiteAttachment>;
    get(id: string): Promise<SuiteAttachment>;
}
