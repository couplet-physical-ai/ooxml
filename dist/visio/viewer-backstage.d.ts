import type { ViewerState } from './controller.js';
import type { LegacyVsdEdit } from 'ooxml-core/visio/load';
import type { CloudFileProvider, CloudOpenedFile, DocumentStorage, VisioFileCommand } from 'ooxml-core/embedding';
import { type VisioTemplateId, type VsdxSource } from 'ooxml-core/visio/ui';
import { type BackstagePage } from './backstage.js';
import type { VisioRegionContext } from 'ooxml-core/visio/ui';
import { type ResolvedVisioCustomization } from './viewer-customization.js';
import { type PdfRangeChoice, type PdfReportSummary } from './viewer-pdf-options.js';
import type { HostFontsOption } from '../fonts/host-fonts.js';
/** What the backstage needs from the element; every action delegates to existing APIs. */
export interface BackstageHost {
    root: ShadowRoot;
    viewport: HTMLElement;
    fileName(): string;
    /** The display language (`locale`, else the Options language, else the page's): see the translator. */
    locale(): string;
    load(source: VsdxSource): Promise<void>;
    createBlankDrawing(): Promise<void>;
    createFromTemplate(template: VisioTemplateId): Promise<void>;
    exportVsdx(): {
        bytes: Uint8Array;
        dirty: boolean;
        keepOriginal?: boolean;
    } | Promise<{
        bytes: Uint8Array;
        dirty: boolean;
        keepOriginal?: boolean;
    }>;
    exportLegacyCopy?(edits: readonly LegacyVsdEdit[]): Promise<Uint8Array>;
    exportSvg(): {
        svg: string;
        pageIndex: number;
    };
    /**
     * A vector PDF of the chosen foreground pages with its per-page report, or a PNG of the
     * current page (viewer-export).
     */
    exportPicture(format: 'pdf' | 'png', pdf?: PdfRangeChoice): Promise<{
        blob: Blob;
        pageIndex: number;
        report?: PdfReportSummary;
    }>;
    closeDocument(): void;
    showOptions(): void;
    announce(message: string | undefined): void;
    noteCount(): number;
    /** File > Print > Page Setup. */
    pageSetup?(): void;
    /** Announces the cancelable `file-command` event; false when the host handles the command. */
    fileCommand?(command: VisioFileCommand): boolean;
    /** Host-owned storage for Save and Open (the element's `storage`), when set. */
    storage?(): DocumentStorage | undefined;
    /** Loads a drawing chosen in a cloud place; resolves once it is open (or rejects). */
    openCloudFile?(file: CloudOpenedFile): Promise<void>;
    /** What the drawing is now; compared after an awaited save to see whether it changed. */
    revision?(): unknown;
    sourceGeneration?(): number;
    /** The drawing (as it was at `revision`) was saved to host storage under `fileName`. */
    savedToStorage?(fileName: string, revision: unknown): void;
    /** The progress of a host save as status text (undefined when it ends); `announce` for a live region. */
    saveProgress?(label: string | undefined, announce: boolean): void;
    /** A save or export failed. Return false if the embedding already reports the error. */
    fileFailed?(error: Error): boolean;
    /** A copy was downloaded: the AutoRecover copy has done its job. */
    downloaded?(): void;
    /** The host customisation: removed pages and commands, and host pages. */
    customization?(): ResolvedVisioCustomization;
    /** The context of a host File tab page. */
    regionContext?(region: string): VisioRegionContext;
    /** The host's `fonts`, registered in the print frame before it prints. */
    fonts?(): HostFontsOption;
}
export declare class ViewerBackstage {
    #private;
    private readonly host;
    constructor(host: BackstageHost);
    get open(): boolean;
    /** The cloud places File > Open offers next to This device (the element's `fileProviders`). */
    setFileProviders(providers: readonly CloudFileProvider[]): void;
    /** Shows the pages in the current display language again (after the locale changes). */
    localize(): void;
    /** Re-applies the host customisation: hidden pages, host pages and their contexts. */
    refreshCustomization(): void;
    show(page?: BackstagePage): void;
    hide(): void;
    wire(): () => void;
    /** Save: download the edited drawing as a copy (File > Save and the Quick Access Toolbar). */
    download(): void;
    /** True while a host save is pending. */
    get saving(): boolean;
    render(state: ViewerState): void;
}
