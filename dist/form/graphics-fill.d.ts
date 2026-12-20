import type { DrawingPictureEffect, PictureEffectPatch } from 'ooxml-core/drawingml';
interface GraphicsFillLabels {
    heading: string;
    color: string;
    reset: string;
    cancel: string;
    close: string;
    apply: string;
}
export declare function pickGraphicsFill(host: HTMLElement | ShadowRoot, effects: readonly DrawingPictureEffect[] | undefined, labels: GraphicsFillLabels): Promise<PictureEffectPatch | undefined>;
export {};
