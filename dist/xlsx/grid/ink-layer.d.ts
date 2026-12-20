import type { GridInk, GridInkTool } from 'ooxml-core/xlsx/ui';
import { type InkStrokeDetail } from '../../ink/ink-canvas.js';
import type { GridView } from './grid-view.js';
export declare class InkLayer implements GridInk {
    #private;
    constructor(view: GridView);
    /** The ruler stays on the canvas while the tool changes; `setTool` places the canvas. */
    setRuler(on: boolean): void;
    setTool(tool: GridInkTool | undefined): void;
    /** Adds a pen stroke (canvas coordinates), drawn on the canvas or before it had loaded. */
    stroke(detail: InkStrokeDetail, pen?: {
        color: string;
        width: number;
    }): void;
    hasSelection(): boolean;
    inkToShape(): Promise<boolean>;
    replaying(): boolean;
    replay(): void;
    destroy(): void;
}
