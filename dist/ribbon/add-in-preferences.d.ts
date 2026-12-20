import type { OfficeAddInHost } from 'ooxml-core/automation/add-ins';
import type { AddInDialogHost } from './add-in-dialog.js';
/** The host's profile-scoped preference store. Bytes are always revalidated when loaded. */
export interface OfficeAddInPreferences {
    read(host: OfficeAddInHost): Promise<readonly Uint8Array[]>;
    write(host: OfficeAddInHost, manifestId: string, bytes: Uint8Array | undefined): Promise<void>;
}
export declare const ADD_IN_PREFERENCES_CHANGED = "office-add-in-preferences-changed";
declare const PREFERENCES: unique symbol;
type Host = AddInDialogHost & {
    [PREFERENCES]?: OfficeAddInPreferences | null;
};
export declare function setOfficeAddInPreferences(host: Host, preferences: OfficeAddInPreferences | null): void;
export declare function addInPreferences(scopes: readonly Host[]): OfficeAddInPreferences | null | undefined;
export {};
