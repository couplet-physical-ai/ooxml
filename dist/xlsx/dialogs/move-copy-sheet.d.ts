import type { EditorContext } from 'ooxml-core/xlsx/ui';
export declare const END = "end";
/** The index a sheet ends up at when moved before `before` (sheet count = move to end). */
export declare function moveTarget(from: number, before: number): number;
export declare function openMoveCopySheet(ctx: EditorContext): Promise<number | undefined>;
