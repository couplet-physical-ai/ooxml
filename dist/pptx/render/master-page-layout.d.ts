import type { CanvasSize } from '../types.js';
export interface MasterPageRect {
    x: number;
    y: number;
    w: number;
    h: number;
}
export declare const DEFAULT_MASTER_PAGE_SIZE: Readonly<CanvasSize>;
export declare const NOTES_MASTER_PLACEHOLDER_RECTS: Readonly<Record<string, MasterPageRect>>;
/** Framework-neutral handout slot geometry, expressed as page fractions. */
export declare function computeHandoutSlotLayout(slidesPerPage: number, slideAspect?: number): MasterPageRect[];
//# sourceMappingURL=master-page-layout.d.ts.map