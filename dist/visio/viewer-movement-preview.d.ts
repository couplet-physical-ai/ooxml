import type { VisioPage } from 'ooxml-core/visio';
import { type VisioPagePoint } from 'ooxml-core/visio/ui';
/** Share existing inert SVG resources; moving a preview never mutates the scene or source. */
export declare function createMovementPreview(svg: SVGSVGElement, page: VisioPage, ids: readonly string[]): {
    update(delta: VisioPagePoint): void;
    dispose(): void;
};
