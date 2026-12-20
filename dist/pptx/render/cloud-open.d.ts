/**
 * File > Open > cloud places (OneDrive, or a host's own provider), shared by all five bindings.
 *
 * A host passes `fileProviders`; the Open page then renders `<pptx-ui-open-places>` (the shared
 * `<office-ui-open-places>`), which lists "This device" plus one place per provider. A file opened there is loaded
 * through the viewer's normal open path, and this controller remembers it so File > Save, Save As
 * and recovery of THIS document go to `file.storage` (and a file the service leaves read-only
 * stays read-only) until another document is loaded. The bindings only render the places and map
 * {@link resolveCloudDocumentView} onto their own storage, edit and name props.
 *
 * @module render/cloud-open
 */
import type { CloudOpenedFile, DocumentStorage } from 'ooxml-core/embedding';
import type { OfficeCloudFilesLabels } from '../../files/cloud-files-labels.js';
import type { OfficeOpenPlacesLabels } from '../../files/open-places.js';
import type { OfficeConnectedServicesLabels } from '../../files/connected-services.js';
import type { PptxController } from './controller/controller.js';
export type { CloudFileProvider, CloudOpenedFile } from 'ooxml-core/embedding';
export type { OfficeOpenPlacesLabels } from '../../files/open-places.js';
export type { OfficeConnectedServicesLabels } from '../../files/connected-services.js';
/** The kinds a PowerPoint File > Open cloud place offers. */
export declare const CLOUD_OPEN_ACCEPT: readonly ['pptx'];
/** Matches every binding's translate function (see `BackstageTranslate`). */
type Translate = (key: string, params?: Record<string, string | number>) => string;
/** The element's labels from the viewer dictionary (`pptx.cloudFiles.<label>`), English fallback. */
export declare function cloudFilesLabels(translate: Translate): OfficeCloudFilesLabels;
/** The labels of `<pptx-ui-open-places>`: the place tabs plus the cloud browser's own. */
export declare function openPlacesLabels(translate: Translate): OfficeOpenPlacesLabels;
/**
 * The labels of File > Account's `<pptx-ui-connected-services>` from the viewer dictionary
 * (`pptx.cloudFiles.connected<Label>`), English fallback. `{provider}` is filled by the element.
 */
export declare function connectedServicesLabels(translate: Translate): OfficeConnectedServicesLabels;
export interface CloudDocumentState {
    /** The cloud file now open, or null when the open document did not come from a cloud place. */
    readonly file: CloudOpenedFile | null;
}
export interface CloudDocumentController extends PptxController<CloudDocumentState> {
    /** A cloud file was opened and loaded: its storage and edit right now apply. */
    open(file: CloudOpenedFile): void;
    /** Another document was loaded (new, device, recent or a host content change). */
    clear(): void;
}
export declare function createCloudDocumentController(): CloudDocumentController;
export interface CloudDocumentHostValues {
    storage: DocumentStorage | undefined;
    canEdit: boolean;
    fileName: string | undefined;
    filePath: string | undefined;
}
/**
 * What the viewer uses for storage, edit right, name and recovery key: the host's own, or the
 * open cloud file's. The stricter edit right wins, so a read-only host stays read-only.
 */
export declare function resolveCloudDocumentView(file: CloudOpenedFile | null, host: CloudDocumentHostValues): CloudDocumentHostValues;
//# sourceMappingURL=cloud-open.d.ts.map