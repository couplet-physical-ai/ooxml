import type { CloudOpenedFile } from 'ooxml-core/embedding';
import type { VisioEdit, CreateVsdxOptions } from 'ooxml-core/visio';
import type { VsdxSource, VisioShapeSelection } from 'ooxml-core/visio/ui';
import { type ViewerOptions } from './viewer-properties.js';
import { type VisioViewerElement } from './viewer-element.js';
import type { ViewerController } from './controller.js';
import type { SvgExportOptions, SvgExportResult } from './export-svg.js';
import type { CurrentPagePrintSnapshotOptions, PrintSnapshot } from './print-snapshot.js';
import type { VsdxExportResult, VisioTemplateId } from 'ooxml-core/visio/ui';
export interface MountedViewer {
    readonly element: VisioViewerElement;
    readonly controller: ViewerController;
    update(options: ViewerOptions): void;
    /** `fileName` names bytes or a blob in the title bar (a File carries its own name). */
    load(source: VsdxSource, fileName?: string): Promise<void>;
    createBlankDrawing(options?: CreateVsdxOptions): Promise<void>;
    createFromTemplate(template: VisioTemplateId): Promise<void>;
    /** Opens a file from a `CloudFileProvider`, as File > Open > OneDrive does (storage, read-only). */
    openCloudFile(file: CloudOpenedFile): Promise<void>;
    applyEdits(edits: readonly VisioEdit[]): Promise<void>;
    selectShapes(shapes: readonly VisioShapeSelection[]): void;
    selectAll(): void;
    clearSelection(): void;
    duplicateSelection(): Promise<void>;
    copySelection(): Promise<void>;
    cutSelection(): Promise<void>;
    pasteSelection(): Promise<void>;
    replacePlainText(pageId: string, shapeId: string, text: string): Promise<void>;
    undo(): Promise<void>;
    redo(): Promise<void>;
    cancelEdit(): void;
    exportVsdx(): VsdxExportResult;
    /** Includes pending VBA project edits. */
    saveDrawing(): Promise<VsdxExportResult>;
    fit(): void;
    setLayerVisibility(pageId: string, layerId: string, visible: boolean | null): void;
    resetLayerVisibility(pageId?: string): void;
    exportSvg(options?: SvgExportOptions): SvgExportResult;
    createPrintSnapshot(options?: CurrentPagePrintSnapshotOptions): PrintSnapshot;
    destroy(): void;
}
/** One client-only lifecycle adapter; framework wrappers forward to this implementation. */
export declare function mountViewer(container: HTMLElement, initial?: ViewerOptions): MountedViewer;
