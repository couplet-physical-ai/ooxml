import type { VisioShape } from 'ooxml-core/visio';
/**
 * An embedded chart object (Insert > Chart) drawn from its own workbook, so it stays sharp at any
 * zoom and follows resizing. Supports both classic `c:chartSpace` charts and Office 2016+ ChartEx
 * (`cx:chartSpace`) charts via the shared SVG painter. The chart's SVG comes from trusted geometry
 * and escaped text and is parsed as a document with anything executable removed. Drawn like a
 * picture: into the shape's y-up frame, flipped back so it reads upright. Until the painter has
 * loaded (a drawing without a chart never loads it) the chart is its labelled frame, marked
 * `data-chart-pending`.
 */
export declare function renderEmbeddedChart(shape: VisioShape): SVGGElement | undefined;
