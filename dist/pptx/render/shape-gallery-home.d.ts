import type { RibbonHomeItem } from './ribbon-home-spec.js';
/** Ribbon-home rows for the gallery; `recent` defaults to the stored Recently Used Shapes. */
export declare function homeShapeGalleryItems(recent?: readonly string[]): readonly RibbonHomeItem[];
/** The preset a Home pick stands for: the `recent:` prefix of the Recently Used row is dropped. */
export declare const homeShapeValue: (value: string) => string;
//# sourceMappingURL=shape-gallery-home.d.ts.map