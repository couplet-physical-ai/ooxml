import type { GridInkTool } from 'ooxml-core/xlsx/ui';
import type { InkStrokeDetail } from '../../ink/ink-canvas.js';
import type { GridView } from './grid-view.js';
/** A recorded stroke and the pen that drew it. */
export type EarlyStroke = InkStrokeDetail & {
    pen: {
        color: string;
        width: number;
    };
};
export declare class EarlyInk {
    #private;
    /** The loaded surface's stroke handler: a stroke finished after it loaded goes straight to it. */
    deliver: ((detail: EarlyStroke) => void) | undefined;
    constructor(view: GridView);
    /** Records the stroke a press on the cells starts with `tool`, until the pointer is released. */
    press(event: PointerEvent, tool: GridInkTool | undefined): void;
    /** The strokes recorded so far, emptied (their preview goes with them). */
    take(): EarlyStroke[];
    destroy(): void;
}
