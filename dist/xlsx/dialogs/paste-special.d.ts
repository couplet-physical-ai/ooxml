import type { PasteOptions } from 'ooxml-core/xlsx';
import type { EditorContext } from 'ooxml-core/xlsx/ui';
export declare function openPasteSpecial(ctx: EditorContext): Promise<PasteOptions | undefined>;
