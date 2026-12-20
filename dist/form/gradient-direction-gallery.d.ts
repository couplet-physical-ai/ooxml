import { type ChartGradientFill, type RectGradientDirection } from 'ooxml-core/drawingml';
import { type OfficeUiGallery } from '../ribbon/gallery.js';
interface DirectionOptions {
    gradient: ChartGradientFill;
    disabled: boolean;
    label: string;
    translate(label: string): string;
    onPick(angle: number): void;
    onRectPick?(direction: RectGradientDirection): void;
    onPathPick?(direction: RectGradientDirection): void;
}
/** Shared Office gallery and chart painter provide previews, focus and popup behavior. */
export declare function createGradientDirectionGallery(doc: Document): {
    element: OfficeUiGallery;
    update: (options: DirectionOptions) => void;
    close: () => void;
};
export {};
