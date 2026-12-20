import { type GraphicInsertIntent, type RibbonInsertState } from '../render/ribbon-insert-state.js';
export type InsertText = (key: string, fallback: string, params?: Record<string, string | number>) => string;
export declare function createGraphicInsert(host: HTMLElement, readState: () => RibbonInsertState, onInserted?: () => void): (intent: GraphicInsertIntent) => void;
//# sourceMappingURL=ribbon-graphic-insert.d.ts.map