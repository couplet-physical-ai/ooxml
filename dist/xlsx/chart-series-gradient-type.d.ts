import type { DrawingFill, DrawingGradientGeometryType } from 'ooxml-core/drawingml';
import type { EditorContext } from 'ooxml-core/xlsx/ui';
/** A native type field that keeps unsupported imported types visible until explicitly changed. */
export declare function createGradientTypeField(ctx: EditorContext, onPick: (type: DrawingGradientGeometryType) => void): {
    element: HTMLLabelElement;
    refresh(fill: Extract<DrawingFill, {
        kind: 'gradient';
    }>, disabled: boolean, rectangularMarks?: boolean): void;
};
