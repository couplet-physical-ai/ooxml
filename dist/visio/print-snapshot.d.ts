import { type VisioDocument } from 'ooxml-core/visio';
import type { CompatibilityNote } from 'ooxml-core/visio/ui';
/** Application guardrails, not printer capabilities or Microsoft Visio limits. */
export declare const PRINT_SNAPSHOT_LIMITS: Readonly<{
    maxPages: 32;
    maxTotalBytes: number;
    maxPageBytes: number;
    maxShapeInstances: 100000;
    maxGeometryInstances: 100000;
    maxPathCharacters: 16000000;
    maxTextCharacters: 1000000;
    maxTextRuns: 100000;
    maxImageBytes: number;
    maxUniqueImagePixels: 64000000;
    maxImageInstancePixels: 256000000;
    maxVectorNodes: 100000;
    maxVectorCommands: 400000;
    maxVectorOperands: 1000000;
    maxPageAxisCssPixels: 4096;
    maxPageAreaCssPixels: 16000000;
    maxTotalAreaCssPixels: 64000000;
    maxValidationShapeVisits: 1000000;
    maxValidationWork: number;
}>;
export type PrintSnapshotLimits = {
    -readonly [K in keyof typeof PRINT_SNAPSHOT_LIMITS]: number;
};
export interface PrintSnapshotOptions {
    /** Explicit output order. Background pages are included as sheets only when selected. */
    readonly pageIndices: readonly number[];
    /** Positive integer limits may lower, but never raise, the hard ceilings. */
    readonly limits?: Partial<PrintSnapshotLimits>;
}
/** Viewer handles always capture exactly the current page. */
export type CurrentPagePrintSnapshotOptions = Omit<PrintSnapshotOptions, 'pageIndices'>;
export interface PrintSnapshotPage {
    readonly pageIndex: number;
    readonly pageId: string;
    readonly pageName: string;
    /** Saved drawing dimensions, not printer paper, margins, orientation or scale. */
    readonly drawingSize: Readonly<{
        width: number;
        height: number;
        unit: 'in';
    }>;
    /** An isolated SVG document. Do not concatenate page trees with colliding resource IDs. */
    readonly svg: string;
    readonly byteLength: number;
    readonly diagnostics: readonly Readonly<CompatibilityNote>[];
}
export interface PrintSnapshotUsage {
    readonly estimatedSvgBytes: number;
    readonly svgBytes: number;
    readonly shapeInstances: number;
    readonly geometryInstances: number;
    readonly pathCharacters: number;
    readonly textCharacters: number;
    readonly textRuns: number;
    /** Raw resources counted once per byte identity per output page, including backgrounds. */
    readonly imageBytes: number;
    readonly uniqueImagePixels: number;
    readonly imageInstancePixels: number;
    /** Includes all clip reference expansions and repeated/background vector instances. */
    readonly vectorNodes: number;
    readonly vectorCommands: number;
    readonly vectorOperands: number;
    readonly totalAreaCssPixels: number;
    readonly validationShapeVisits: number;
    /** Conservative bytes, characters and records across validation and the private copy pass. */
    readonly validationWork: number;
}
export interface PrintSnapshot {
    readonly appearance: 'saved-display';
    readonly pageIndices: readonly number[];
    readonly pages: readonly PrintSnapshotPage[];
    readonly byteLength: number;
    readonly limits: Readonly<PrintSnapshotLimits>;
    readonly usage: PrintSnapshotUsage;
    readonly limitations: readonly string[];
}
/**
 * Synchronously prepare bounded, immutable page artifacts through the shared SVG renderer.
 * Requires its DOM/serializer, but never mounts nodes, downloads, fetches, opens frames or prints.
 * Canonical scene/raster validation is repeated on every call. No source object is frozen.
 * Conservative budgets include hidden content and can reject otherwise exportable individual pages.
 */
export declare function createPrintSnapshot(model: VisioDocument, options: PrintSnapshotOptions): PrintSnapshot;
