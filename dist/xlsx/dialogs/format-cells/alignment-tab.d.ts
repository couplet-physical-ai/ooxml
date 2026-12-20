import type { FormatTab, TabInit } from 'ooxml-core/xlsx/ui';
/** Excel's textRotation (0-90 up, 91-180 down) as dialog degrees (-90 to 90). */
export declare const rotationToDegrees: (r: number) => number;
export declare const degreesToRotation: (d: number) => number;
export declare function alignmentTab(init: TabInit): FormatTab;
