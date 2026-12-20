import type { PptxImageLikeElement } from 'ooxml-core/pptx';
import type { PictureRibbonState, PictureStripGroup } from './picture-ribbon-state.js';
declare const COMMANDS: {
    readonly 'picture-adjust': readonly [readonly ['adjust.removeBackground', 'removeBackground', 'Remove Background', 'crop'], readonly ['adjust.compress', 'compress', 'Compress Pictures', 'image'], readonly ['adjust.changePicture', 'changePicture', 'Change Picture', 'image'], readonly ['adjust.resetPicture', 'resetPicture', 'Reset Picture', 'reset'], readonly ['adjust.resetSize', 'resetSize', 'Reset Picture & Size', 'reset']];
    readonly 'picture-styles': readonly [readonly ['pictureStyles.border', 'border', 'Picture Border', 'pencil'], readonly ['pictureStyles.layout', 'layout', 'Picture Layout', 'layout']];
    readonly 'picture-accessibility': readonly [readonly ['accessibility.altText', 'altText', 'Alt Text', 'accessibility']];
    readonly 'picture-arrange': readonly [readonly ['arrange.rotateRight', 'rotateRight', 'Rotate Right 90°', 'rotate-right'], readonly ['arrange.rotateLeft', 'rotateLeft', 'Rotate Left 90°', 'rotate-left'], readonly ['arrange.selectionPane', 'selectionPane', 'Selection Pane', 'list']];
};
type PictureCommand = (typeof COMMANDS)[PictureStripGroup][number][1];
export type PictureDialogCommand = Extract<PictureCommand, 'removeBackground' | 'compress' | 'changePicture' | 'resetSize' | 'border' | 'layout'> | 'resetPicture';
export interface PictureDialogContext {
    host: HTMLElement;
    picture: PptxImageLikeElement;
    state: () => PictureRibbonState | undefined;
    text: (key: string, fallback: string) => string;
    signal: AbortSignal;
    cancel: () => void;
}
export interface PptxPictureRibbonElement extends HTMLElement {
    family: PictureStripGroup;
    state: PictureRibbonState | undefined;
}
declare global {
    interface HTMLElementTagNameMap {
        'pptx-ui-picture-ribbon': PptxPictureRibbonElement;
    }
}
export declare function definePptxPictureRibbon(registry: CustomElementRegistry): void;
export {};
//# sourceMappingURL=picture-ribbon.d.ts.map