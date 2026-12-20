import type { Color } from 'ooxml-core/xlsx';
import type { EditorContext } from 'ooxml-core/xlsx/ui';
/** Resolves with `{ color }` (color undefined for No Color); undefined when cancelled. */
export declare function openTabColorDialog(ctx: EditorContext): Promise<{
    color: Color | undefined;
} | undefined>;
