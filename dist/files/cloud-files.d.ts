import { nothing } from 'lit';
import type { CloudEntry, CloudFileKind, CloudFileProvider, CloudOpenedFile } from 'ooxml-core/embedding';
import { OfficeElement } from '../base.js';
import { type OfficeCloudFilesLabels } from './cloud-files-labels.js';
import { type CloudFilesCrumb, type CloudFilesView } from './cloud-files-view.js';
export { DEFAULT_CLOUD_FILES_LABELS, type OfficeCloudFilesLabels } from './cloud-files-labels.js';
/** Detail of the bubbling, composed `office-cloud-file-open` event. */
export interface OfficeCloudFileOpenDetail {
    providerId: string;
    file: CloudOpenedFile;
}
export type OfficeCloudFileOpenEvent = CustomEvent<OfficeCloudFileOpenDetail>;
type View = CloudFilesView;
type Crumb = CloudFilesCrumb;
/**
 * `<office-ui-cloud-files>`: browse and open files from one or more `CloudFileProvider`s (OneDrive,
 * or a host's own). Properties: `providers`, `accept` (default all four Office kinds; a file of
 * another kind is listed but `aria-disabled`, folders are always enterable), `labels` (partial,
 * English defaults), `searchDelay` (ms, default 300) and `locale` (dates). Opening a file emits the
 * bubbling, composed `office-cloud-file-open` event with `{ providerId, file }`; a failure shows
 * inline and emits nothing. In-flight listings are aborted when the user navigates away.
 */
export declare class OfficeUiCloudFiles extends OfficeElement {
    static styles: import("lit").CSSResult[];
    static properties: {
        providers: {
            attribute: boolean;
        };
        accept: {
            attribute: boolean;
        };
        labels: {
            attribute: boolean;
        };
        searchDelay: {
            type: NumberConstructor;
            attribute: string;
        };
        locale: {
            type: StringConstructor;
        };
        active: {
            state: boolean;
        };
        view: {
            state: boolean;
        };
        path: {
            state: boolean;
        };
        entries: {
            state: boolean;
        };
        next: {
            state: boolean;
        };
        loading: {
            state: boolean;
        };
        error: {
            state: boolean;
        };
        query: {
            state: boolean;
        };
        opening: {
            state: boolean;
        };
        progress: {
            state: boolean;
        };
        focusIndex: {
            state: boolean;
        };
    };
    providers: readonly CloudFileProvider[];
    accept: readonly CloudFileKind[];
    labels: Partial<OfficeCloudFilesLabels>;
    searchDelay: number;
    locale: string | undefined;
    active: string | undefined;
    view: View;
    path: readonly Crumb[];
    entries: readonly CloudEntry[];
    next: string | undefined;
    loading: boolean;
    error: string;
    query: string;
    opening: string | undefined;
    progress: {
        loaded: number;
        total?: number;
    } | undefined;
    focusIndex: number;
    private listAbort;
    private openAbort;
    private searchTimer;
    private accountKey;
    private subscriptions;
    constructor();
    private get text();
    /** The provider being browsed: the chosen one, else the first. */
    get provider(): CloudFileProvider | undefined;
    connectedCallback(): void;
    disconnectedCallback(): void;
    protected willUpdate(changed: Map<PropertyKey, unknown>): void;
    private subscribe;
    private unsubscribe;
    private onAccountChange;
    /** Reload from scratch when the browsed provider or its account changed. */
    private syncAccount;
    private fetch;
    private load;
    private show;
    private enter;
    private signIn;
    private signOut;
    private onSearchInput;
    private accepted;
    /** Folders navigate; accepted files download and then emit `office-cloud-file-open`. */
    private activate;
    private openLink;
    private run;
    private onKeydown;
    /** The template's view of this element: its state and bound actions. */
    private viewModel;
    protected render(): typeof nothing | import("lit").TemplateResult<1>;
}
export declare const defineCloudFiles: import("../index.js").Definer;
