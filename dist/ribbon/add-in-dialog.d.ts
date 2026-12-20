import type { OfficeAddInHost } from 'ooxml-core/automation/add-ins';
import { type OfficeServiceText } from '../dialog/office-service-dialog.js';
import { type OfficeAddInSelection } from './add-in-runtime-settings.js';
import type { syncInstalledRibbonTabs } from './add-in-tabs.js';
export type AddInDialogMode = 'getAddIns' | 'myAddIns';
export type AddInDialogProduct = OfficeAddInHost | 'visio';
export type AddInDialogHost = HTMLElement | ShadowRoot;
declare const RESTORE: unique symbol;
declare const OPENING: unique symbol;
declare const OPEN_DIALOG: unique symbol;
type PendingHost = AddInDialogHost & {
    [OPENING]?: boolean;
    [OPEN_DIALOG]?: WeakRef<HTMLElement>;
    [RESTORE]?: Promise<void>;
};
/** PowerPoint may render ribbon controls inside a shadow tree or a standalone toolbar. */
export declare function officeAddInsMount(control: HTMLElement): AddInDialogHost | null;
/** Register the on-demand add-in dialog in a browser or custom element registry. */
export declare function defineOfficeAddInsDialog(registry?: CustomElementRegistry): Promise<void>;
export interface OpenAddInsOptions {
    host: AddInDialogHost;
    mode: AddInDialogMode;
    t: OfficeServiceText;
    product: AddInDialogProduct;
    manifestLocale: string;
    scopes: readonly AddInDialogHost[];
    selection?: () => OfficeAddInSelection | undefined | Promise<OfficeAddInSelection | undefined>;
    /**
     * Puts the installed add-ins' tabs on a ribbon that has no `setInstalledAddInTabs` of its own.
     * The product passes `syncInstalledRibbonTabs`, which its ribbon already loaded, so the add-in
     * chunks do not import the ribbon elements a second way (that would split them into chunks of
     * their own in every product bundle).
     */
    syncTabs?: typeof syncInstalledRibbonTabs;
}
export declare function mountedAddInRestore(host: PendingHost): Promise<void> | undefined;
export declare function watchOfficeAddIns(host: PendingHost, t: OfficeServiceText, product: OfficeAddInHost, locale: () => string, selection?: OpenAddInsOptions['selection'], syncTabs?: OpenAddInsOptions['syncTabs']): () => void;
export declare function openOfficeAddIns(host: AddInDialogHost, mode: AddInDialogMode, t: OfficeServiceText, product: AddInDialogProduct, locale: string, selection?: OpenAddInsOptions['selection'], syncTabs?: OpenAddInsOptions['syncTabs'], dialogParent?: AddInDialogHost): Promise<void>;
export {};
