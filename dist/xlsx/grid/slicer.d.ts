import { type SlicerFrameObject, type SlicerItem, type Workbook } from 'ooxml-core/xlsx';
import type { EditorContext } from 'ooxml-core/xlsx/ui';
/** What the user toggled on a slicer; kept only in the open editor, as Excel does. */
export interface SlicerUiState {
    multi: boolean;
    anchor?: string;
}
export interface SlicerPaint {
    ctx: EditorContext;
    workbook: Workbook | undefined;
    state: SlicerUiState;
}
/** The slicer cache and items behind a frame, or undefined when it cannot be resolved. */
export declare function slicerOf(workbook: Workbook | undefined, frame: SlicerFrameObject): {
    slicer: import("ooxml-core/xlsx").Slicer;
    cache: import("ooxml-core/xlsx").SlicerCache;
    items: SlicerItem[];
} | undefined;
/** Paints one slicer into its drawing node (header, tool buttons and item buttons). */
export declare function paintSlicer(node: HTMLElement, frame: SlicerFrameObject, width: number, height: number, paint: SlicerPaint): void;
/** The keys a click on `key` leaves selected (`null` means every item). */
export declare function slicerClickResult(items: readonly SlicerItem[], key: string, event: Pick<PointerEvent, 'ctrlKey' | 'metaKey' | 'shiftKey'>, state: SlicerUiState): string[] | null;
