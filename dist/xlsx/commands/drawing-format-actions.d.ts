import type { EditorContext } from 'ooxml-core/xlsx/ui';
import type { DrawingFormatAction, FormatApply, FormatSelection } from './drawing-format.js';
export type FormatGuard = () => boolean;
export declare function bounded(input: HTMLInputElement): number | undefined;
export declare function runDrawingFormat(ctx: EditorContext, selected: FormatSelection, live: FormatGuard, apply: FormatApply, id: DrawingFormatAction, arg: unknown): Promise<void>;
