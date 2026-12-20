import type { EditorContext } from 'ooxml-core/xlsx/ui';
import { type FormatGuard } from './drawing-format-actions.js';
import type { DrawingFormatAction, FormatApply, FormatSelection } from './drawing-format.js';
export declare function runPictureAdjustment(ctx: EditorContext, selected: Extract<FormatSelection, {
    kind: 'picture';
}>, live: FormatGuard, apply: FormatApply, id: DrawingFormatAction, arg: unknown): Promise<void>;
