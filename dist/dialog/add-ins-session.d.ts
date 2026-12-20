import type { LocalAddIn } from 'ooxml-core/automation/add-ins';
import type { OpenAddInsOptions } from '../ribbon/add-in-dialog.js';
export interface AddInPreview {
    addIn: LocalAddIn;
    bytes: Uint8Array;
    previous: LocalAddIn | undefined;
}
export declare function addInSession(options: OpenAddInsOptions, restoreFocus?: () => void): {
    catalog: readonly import("../index.js").OfficeAddInCatalogEntry[];
    storefront: import("../index.js").OfficeAddInStorefront;
    resolver: import("../index.js").OfficeAddInMarketplaceResolver | null | undefined;
    host: import("../ribbon/add-in-dialog.js").AddInDialogHost;
    installed: Map<string, LocalAddIn>;
    launcher: {
        pane: (addIn: LocalAddIn, source?: string | null) => {
            reason: string;
            url?: never;
            runtime?: never;
        } | {
            reason?: never;
            url: URL;
            runtime: import("../index.js").OfficeAddInRuntime;
        };
        open: (addIn: LocalAddIn, source?: string, restoreFocus?: () => void) => Promise<void>;
        close: (id: string) => void;
    };
    syncTabs: () => any;
    restore: ((signal: AbortSignal, saved?: readonly Uint8Array[]) => Promise<void>) | undefined;
    tabs: import("../ribbon/add-in-installed-tabs.js").EditorAddIn[];
    t: import("./office-service-dialog.js").OfficeServiceText;
    product: import("../ribbon/add-in-dialog.js").AddInDialogProduct;
    locale: string;
    manifestOptions: (selection?: boolean) => {
        locale: string;
        capabilities: {
            sets: Map<string, string>;
        } | {
            sets?: never;
        };
    };
    refreshRuntime(signal: AbortSignal): Promise<void>;
    restoreFocus: () => void;
    install({ addIn, bytes, previous }: AddInPreview): Promise<void>;
    remove(id: string): Promise<void>;
};
export type AddInSession = ReturnType<typeof addInSession>;
export declare function restoreMountedAddIns(options: OpenAddInsOptions, signal: AbortSignal, files: readonly Uint8Array[], clearTabs: boolean): Promise<void>;
export declare function refreshMountedAddIns(options: OpenAddInsOptions, signal: AbortSignal): Promise<void>;
