/**
 * A chart Format pane source over a `ChartSpace` (`ooxml-core/chart`): the
 * neutral view every product can give the pane once its chart model is a
 * `ChartSpace`. It offers shared fill, outline, effects, text, 3-D, series
 * analysis, axis, legend and label edits. Each series' capabilities decide
 * which analysis and secondary-axis controls appear. Picture fills are offered
 * when the host says it saves them (`pictures`): the shared painter draws the
 * pictures in `ChartSpace.pictureSources`, and the host stores a pending
 * picture on save (`chart/picture-parts`: `embedChartSpacePictures`). Colours
 * resolve through `theme` when given.
 *
 * @module chart/format-pane-space
 */
import type { ChartRangeNumbers, ChartSpace } from 'ooxml-core/chart';
import type { DrawingColorTheme } from 'ooxml-core/drawingml';
import type { ChartFormatSource } from './format-pane-view.js';
export interface ChartSpaceFormatSourceOptions {
    /** Resolves scheme colours (`accent1`, `dk1`...) to hex. */
    theme?: DrawingColorTheme;
    /** Hosts with a narrower edit contract (for example ChartEx) can retain the basic pane. */
    advanced?: boolean;
    /**
     * Reads a cell range of the host's workbook (Excel), for custom error-bar sources. Without it
     * a range is taken only where the chart already caches its cells.
     */
    resolveRange?: ChartRangeNumbers;
    /**
     * Offer Picture or texture fill: the host keeps `ChartSpace.pictureSources` for the pictures it
     * loaded and stores pending pictures when it saves (`embedChartSpacePictures`).
     */
    pictures?: boolean;
}
/** The Format pane source of `space`. */
export declare function chartSpaceFormatSource(space: ChartSpace, options?: ChartSpaceFormatSourceOptions): ChartFormatSource;
