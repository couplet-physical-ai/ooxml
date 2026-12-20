import type { PptxImageLikeElement } from 'ooxml-core/pptx';
import type { PictureDialogContext } from './picture-ribbon.js';
export declare function pictureDialog(context: PictureDialogContext, title: string, apply: () => void, options?: {
    apply?: string;
    cancel?: string;
}): {
    body: HTMLDivElement;
    status: HTMLDivElement;
    sync: (ready: boolean, action?: string) => void;
    show(): void;
    fail(): void;
    close: () => void;
};
export declare function pictureField(control: HTMLElement, label: string): HTMLLabelElement;
export declare function commitPicture(context: PictureDialogContext, patch: Partial<PptxImageLikeElement>): boolean;
export declare function pictureSource(context: PictureDialogContext, picture: PptxImageLikeElement, original?: boolean): Promise<Blob>;
//# sourceMappingURL=picture-dialog-frame.d.ts.map