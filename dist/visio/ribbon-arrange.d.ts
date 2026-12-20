/** Which Shape Styles controls a contextual tab keeps (Quick Styles apply to whole shapes). */
export interface ShapeStylesOptions {
    label?: string;
    parts?: readonly ('quick' | 'fill' | 'line' | 'effects')[];
}
/** Shape Styles: Quick Styles, Fill, Line and Effects (Home and the Format tabs). */
export declare function shapeStylesGroup(doc: Document, options?: ShapeStylesOptions): HTMLElement;
/** Arrange: Align, Position, order and Group (Home and Shape Format). */
export declare function arrangeGroup(doc: Document): HTMLElement;
