import { type DefinedName } from 'ooxml-core/xlsx';
import type { EditorContext } from 'ooxml-core/xlsx/ui';
export type LabelEdge = 'top' | 'left' | 'bottom' | 'right';
/** Turns label text into a valid name: spaces to `_`, other invalid characters dropped. */
export declare function sanitizeName(label: string): string | undefined;
/** The names a selection yields for the chosen label edges. */
export declare function namesFromSelection(ctx: EditorContext, edges: readonly LabelEdge[]): DefinedName[];
export declare function openCreateNames(ctx: EditorContext): Promise<number | undefined>;
