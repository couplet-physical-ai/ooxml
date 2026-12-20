import type { AddInDialogHost } from './add-in-dialog.js';
/** The text selection of the editor that opened the pane; a pane reads and writes through it. */
export interface OfficeAddInSelection {
    readText(): string | undefined;
    writeText(text: string): boolean;
}
export interface OfficeAddInRuntime {
    /** Approved publisher-controlled HTTPS origins. */
    origins: readonly string[];
    /**
     * The embedding page enforces a Content Security Policy whose frame-src restricts
     * frame navigations, including redirects, to the approved publisher origins.
     * Set this only after applying that policy. The runtime blocks panes without it.
     */
    frameSrcEnforced: true;
    /** Optional adapter for a host with its own live document integration. */
    selection?: () => OfficeAddInSelection | undefined;
}
export declare const ADD_IN_RUNTIME_CHANGED = "office-add-in-runtime-changed";
export declare const ADD_IN_RUNTIME_REFRESHED = "office-add-in-runtime-refreshed";
/** Opt into compatible task panes in this scope. Passing null disables inherited access. */
export declare function setOfficeAddInRuntime(host: AddInDialogHost, runtime: OfficeAddInRuntime | null): void;
export declare function addInRuntime(scopes: readonly AddInDialogHost[]): OfficeAddInRuntime | null | undefined;
export declare function allowedPaneUrl(source: string, runtime: OfficeAddInRuntime | null | undefined): URL | undefined;
