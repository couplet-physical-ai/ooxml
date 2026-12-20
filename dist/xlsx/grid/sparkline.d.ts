import type { SparklineView } from 'ooxml-core/xlsx';
/** Builds the `<svg class="xg-spark">` for a `w` x `h` px cell at `zoom` percent. */
export declare function sparklineSvg(doc: Document, view: SparklineView, w: number, h: number, zoom: number): Element;
