import { type EditSession, type DrawingObject } from 'ooxml-core/xlsx';
import type { EditorContext } from 'ooxml-core/xlsx/ui';
/** Assigning a procedure never runs it. Preserve the original spelling until the user changes it. */
export declare function openButtonMacro(ctx: EditorContext, session: EditSession, sheet: number, index: number, button: DrawingObject): Promise<boolean | undefined> | undefined;
