import type { PptxData, PptxElement, PptxHandler as Handler, PptxSlide } from 'ooxml-core/pptx';
export interface SlidePackageClipboardSnapshot {
    handler: Handler;
    slides: readonly PptxSlide[];
    templateElementsBySlideId: Readonly<Record<string, readonly PptxElement[]>>;
    allowExternalImages?: boolean;
    editable?: boolean;
}
export interface SlidePackageClipboardPaste {
    handler: Handler;
    data: PptxData;
    slides: PptxSlide[];
    templateElementsBySlideId: Record<string, PptxElement[]>;
    mediaUrls: Map<string, string>;
    insertAt: number;
    count: number;
}
export interface SlidePackageClipboardHost {
    getSnapshot(): SlidePackageClipboardSnapshot | null;
    /**
     * A PNG of the first copied slide, offered to other applications beside the package (as
     * PowerPoint does). Optional; a failed or missing picture never fails the copy.
     */
    renderSlidePng?(index: number): Promise<Blob | null>;
    /** Adopt the handler/model through the binding's single history transaction. */
    commit(result: SlidePackageClipboardPaste): void;
}
/** Browser transport and resource ownership; all package operations remain in core. */
export declare function createSlidePackageClipboard(initialHost: SlidePackageClipboardHost): {
    updateHost(next: SlidePackageClipboardHost): void;
    copy(indexes: readonly number[]): Promise<void>;
    paste(insertAt: number): Promise<void>;
    importSlides(insertAt: number, source: ArrayBuffer, slideIndices: readonly number[]): Promise<void>;
    dispose(): void;
};
export type SlidePackageClipboard = ReturnType<typeof createSlidePackageClipboard>;
//# sourceMappingURL=slide-package-clipboard.d.ts.map