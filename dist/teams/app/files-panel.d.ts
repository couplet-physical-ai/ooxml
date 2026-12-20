import { type PropertyValues } from 'lit';
import { TeamsLitElement } from '../i18n/lit-element.js';
import { type FileSortField, type FileSortDirection, type FileEntry, type TeamsClient, type FileTransferProgress } from 'ooxml-core/teams';
/** File controls bind to channel-capturing core actions; uploaded bytes never enter UI state. */
export declare class TeamsFilesPanel extends TeamsLitElement {
    static styles: import("lit").CSSResult;
    static properties: {
        client: {
            attribute: boolean;
        };
        files: {
            attribute: boolean;
        };
        channelId: {
            attribute: boolean;
        };
        channelName: {
            attribute: boolean;
        };
        canUpload: {
            type: BooleanConstructor;
        };
        query: {
            state: boolean;
        };
        creating: {
            state: boolean;
        };
        sortField: {
            state: boolean;
        };
        sortDirection: {
            state: boolean;
        };
        busy: {
            state: boolean;
        };
        error: {
            state: boolean;
        };
        destination: {
            state: boolean;
        };
        transfer: {
            state: boolean;
        };
        canceled: {
            state: boolean;
        };
    };
    client: TeamsClient | null;
    files: FileEntry[];
    channelId: string;
    channelName: string;
    canUpload: boolean;
    query: string;
    creating: boolean;
    sortField: FileSortField;
    sortDirection: FileSortDirection;
    busy: boolean;
    error: string;
    destination: string;
    transfer: FileTransferProgress | null;
    canceled: boolean;
    private active;
    private retry;
    constructor();
    disconnectedCallback(): void;
    connectedCallback(): void;
    protected updated(changed: PropertyValues<this>): void;
    private emit;
    private run;
    private upload;
    private create;
    private closeWorkbookForm;
    private sortHeading;
    private get displayedFiles();
    /** After a preview, restore the original row or the search control if the file disappeared. */
    focusFile(messageId: string, name: string, url: string | undefined): Promise<void>;
    protected render(): import("lit").TemplateResult<1>;
}
export declare const defineTeamsFilesPanel: import("../../index.js").Definer;
