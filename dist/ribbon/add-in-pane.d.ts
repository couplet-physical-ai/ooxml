import type { OfficeAddInHost } from 'ooxml-core/automation/add-ins';
import type { OfficeServiceText } from '../dialog/office-service-dialog.js';
import type { AddInDialogHost } from './add-in-dialog.js';
import { type OfficeAddInSelection } from './add-in-runtime-settings.js';
interface PaneOptions {
    id: string;
    url: URL;
    name: string;
    product: OfficeAddInHost;
    permissions: readonly string[];
    selection: OfficeAddInSelection | undefined;
    active: () => boolean;
    scopes: readonly AddInDialogHost[];
    t: OfficeServiceText;
    restoreFocus: () => void;
}
export declare function openAddInPane(host: AddInDialogHost, options: PaneOptions): void;
export {};
