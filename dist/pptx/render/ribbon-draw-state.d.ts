import type { DrawPenPreset } from './draw-canvas.js';
export type RibbonDrawTool = 'select' | 'pen' | 'highlighter' | 'eraser' | 'freeform';
export declare function toolForDrawPreset(kind: DrawPenPreset['kind']): RibbonDrawTool;
export interface RibbonDrawViewState {
    tool: RibbonDrawTool;
    color: string;
    width: number;
    editable: boolean;
    recentColors?: readonly string[];
    translate?: (key: string) => string;
}
export type RibbonDrawIntent = {
    kind: 'tool';
    value: RibbonDrawTool;
} | {
    kind: 'width';
    value: number;
} | {
    kind: 'preset';
    value: DrawPenPreset;
} | {
    kind: 'color';
    value: string;
    committed: boolean;
};
export declare const DRAW_RIBBON_TOOLS: readonly {
    id: RibbonDrawTool;
    icon: string;
    key: string;
    fallback: string;
}[];
export declare const DRAW_WIDTH_PRESETS: readonly [1, 2, 3, 4, 6, 8, 12, 16];
export declare function drawLabel(state: RibbonDrawViewState, key: string, fallback: string): string;
/** Reject malformed programmatic intents as well as disabled pointer/keyboard picks. */
export declare function canRequestDraw(state: RibbonDrawViewState, intent: RibbonDrawIntent): boolean;
//# sourceMappingURL=ribbon-draw-state.d.ts.map