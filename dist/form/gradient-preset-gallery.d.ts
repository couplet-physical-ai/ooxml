import { type DrawingFill } from 'ooxml-core/drawingml';
import { type OfficeUiGallery } from '../ribbon/gallery.js';
interface PresetOptions {
    fill: DrawingFill;
    disabled: boolean;
    label: string;
    translate(label: string): string;
    onPick(id: number): void;
}
/** Native preset paint with the shared Office popup and keyboard navigation. */
export declare function createGradientPresetGallery(doc: Document): {
    element: OfficeUiGallery;
    close: () => void;
    update(options: PresetOptions): void;
};
export {};
