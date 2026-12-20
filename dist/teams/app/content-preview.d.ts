import { nothing, type PropertyValues } from 'lit';
import { TeamsLitElement } from '../i18n/lit-element.js';
import { type ContentKind, type OfficeKind, type FileOperationOptions } from 'ooxml-core/teams';
import type { OpenFileDetail } from './teams-app.js';
/** Trusted host adapters return an embedding page URL, not an Office file URL. */
export type FileEmbeds = Partial<Record<OfficeKind, (detail: OpenFileDetail) => string>>;
export type SaveFileCopy = (file: File, options?: FileOperationOptions) => Promise<void>;
export declare class TeamsContentPreview extends TeamsLitElement {
    static styles: import("lit").CSSResult;
    static properties: {
        detail: {
            attribute: boolean;
        };
        focusHeadingOnOpen: {
            attribute: boolean;
        };
        embeds: {
            attribute: boolean;
        };
        saveCopy: {
            attribute: boolean;
        };
        editing: {
            state: boolean;
        };
        dirty: {
            state: boolean;
        };
        saving: {
            state: boolean;
        };
        saveError: {
            state: boolean;
        };
        saved: {
            state: boolean;
        };
        downloaded: {
            state: boolean;
        };
        status: {
            state: boolean;
        };
        text: {
            state: boolean;
        };
        frame: {
            state: boolean;
        };
        native: {
            state: boolean;
        };
        error: {
            state: boolean;
        };
    };
    detail: OpenFileDetail | null;
    focusHeadingOnOpen: boolean;
    embeds: FileEmbeds;
    saveCopy: SaveFileCopy | undefined;
    editing: boolean;
    dirty: boolean;
    saving: boolean;
    saveError: string;
    saved: boolean;
    downloaded: boolean;
    private revision;
    private saveAbort;
    private readonly beforeUnload;
    status: 'loading' | 'ready' | 'error';
    text: string;
    frame: string | null;
    native: ContentKind | null;
    error: string;
    private abort;
    private retryable;
    constructor();
    protected updated(changed: PropertyValues<this>): void;
    disconnectedCallback(): void;
    connectedCallback(): void;
    /** Called by the workspace before replacing this pane. */
    canLeave(retry?: () => void): boolean;
    private commitPendingEdit;
    private load;
    private toggleWorkbook;
    private saveWorkbookCopy;
    private cancelWorkbookSave;
    protected render(): typeof nothing | import("lit").TemplateResult<1>;
}
export declare const defineTeamsContentPreview: import("../../index.js").Definer;
