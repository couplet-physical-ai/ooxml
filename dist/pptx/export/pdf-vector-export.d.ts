import { type PdfFontFile } from 'ooxml-core/pdf/write';
import type { PptxSlide } from 'ooxml-core/pptx';
import type { SlideSizeEmu } from '../render/slide-size.js';
import type { CanvasSize } from '../types.js';
import { type PdfExportDiagnostic } from './pdf-export-diagnostics.js';
import type { PdfSlideSelection } from './pdf-vector-select.js';
import type { RasterStrategyOptions } from './rasterize-element-strategy.js';
export interface VectorPdfExportOptions extends PdfSlideSelection {
    /** The document the stages are mounted in (fonts are read from its `@font-face` rules). */
    document: Document;
    /** The deck's slides, with optional metadata for links and bookmarks. */
    slides: readonly Partial<Pick<PptxSlide, 'hidden' | 'name' | 'elements' | 'notes' | 'notesSegments' | 'notesShapes'>>[];
    canvasSize: CanvasSize;
    /** `p:sldSz`, for an exact page size; the canvas size otherwise. */
    slideSize?: Pick<SlideSizeEmu, 'widthEmu' | 'heightEmu'>;
    /**
     * Mount slide `index` laid out at the canvas size and resolve to its stage element once it
     * has painted; `null` skips the slide. The stage stays mounted until the next call.
     */
    mountSlide: (index: number) => Promise<HTMLElement | MountedPdfSlide | null | undefined>;
    /**
     * Extra TrueType fonts to embed (subset). The deck's own embedded fonts are found in the
     * page's `@font-face` rules; nothing is downloaded for the PDF.
     */
    fonts?: readonly PdfFontFile[];
    /** Document title for the PDF's Info dictionary. */
    title?: string;
    /** Device pixels per CSS px for effects drawn as pictures. Default 2. */
    rasterScale?: number;
    /** Editor chrome the binding marks its own way (beyond `data-export-ignore`). */
    ignoreElement?: (element: Element) => boolean;
    /** The binding's html2canvas driver, the last resort for a picture capture. */
    html2canvasFallback?: RasterStrategyOptions['html2canvasFallback'];
    signal?: AbortSignal;
    onProgress?: (done: number, total: number) => void;
}
/** A mounted capture stage with the binding's html2canvas driver for it. */
export interface MountedPdfSlide {
    stage: HTMLElement;
    html2canvasFallback?: RasterStrategyOptions['html2canvasFallback'];
}
export interface VectorPdfSlideReport {
    /** 0-based slide index. */
    index: number;
    /** `vector` is paths and text (with any effects as pictures); `picture` is one image. */
    mode: 'vector' | 'picture';
    /** Elements of a `vector` slide drawn as pictures of just themselves. */
    pictures: number;
    diagnostics: PdfExportDiagnostic[];
}
export interface VectorPdfExportResult {
    blob: Blob;
    bytes: Uint8Array<ArrayBuffer>;
    slides: VectorPdfSlideReport[];
    /** Every distinct diagnostic of every slide, for one notice. */
    diagnostics: PdfExportDiagnostic[];
    /** Families embedded as subsets. */
    embeddedFonts: string[];
}
/** Export the selected slides as a vector PDF (see the module comment). */
export declare function exportSlidesVectorPdf(options: VectorPdfExportOptions): Promise<VectorPdfExportResult>;
//# sourceMappingURL=pdf-vector-export.d.ts.map