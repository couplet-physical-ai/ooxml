import { type VisioDocument, type VisioPage } from 'ooxml-core/visio';
import { type CompatibilityNote } from 'ooxml-core/visio/ui';
export declare const MAX_SVG_EXPORT_BYTES: number;
export interface SvgExportOptions {
    /** UTF-8 output ceiling. May lower, but never raise, the 16 MiB safety limit. */
    maxBytes?: number;
}
export interface SvgExportResult {
    readonly svg: string;
    readonly byteLength: number;
    readonly pageIndex: number;
    readonly pageName: string;
    /** Saved page dimensions in inches, independent of viewport zoom. */
    readonly width: number;
    readonly height: number;
    readonly diagnostics: CompatibilityNote[];
}
/**
 * Export one page through the shared renderer, including its resolved backgrounds.
 * Requires a browser DOM at call time, never uploads, downloads or mutates viewer state.
 * Conservative preflight limits can reject a page whose eventual serialization would be smaller.
 */
export declare function exportPageSvg(model: VisioDocument, pageIndex?: number, options?: SvgExportOptions): SvgExportResult;
/** @internal Call only after canonical scene validation. Shared conservative allocation preflight. */
export declare function estimatePageSvgBytes(model: VisioDocument, page: VisioPage, maxBytes: number): number;
