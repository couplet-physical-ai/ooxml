export interface SheetPointerEventLike {
    clientY: number;
    pointerId: number;
    currentTarget?: {
        setPointerCapture?(pointerId: number): void;
        releasePointerCapture?(pointerId: number): void;
    };
}
export interface SheetDismissGesture {
    pointerDown(event: SheetPointerEventLike): void;
    pointerMove(event: SheetPointerEventLike): void;
    pointerUp(event: SheetPointerEventLike): void;
    cancel(event: SheetPointerEventLike): void;
}
/** Framework-neutral downward drag recognizer for mobile bottom sheets. */
export declare function createSheetDismissGesture(onOffset: (offset: number, dragging: boolean) => void, onDismiss: () => void, threshold?: number): SheetDismissGesture;
//# sourceMappingURL=sheet-dismiss.d.ts.map