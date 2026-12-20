import type { ShapeNode } from 'ooxml-core/xlsx';
type Paragraphs = NonNullable<ShapeNode['equationParagraphs']>;
/** Mounts into the SVG shape's text rectangle so rotation, scaling and grouping follow the shape. */
export declare function mountShapeEquations(svg: Element, data: readonly {
    paragraphs: Paragraphs;
    scale: number;
}[], label: string): void;
export {};
