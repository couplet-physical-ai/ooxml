import type { ChartFormatSection } from './format-pane-types.js';
import type { ChartFormatThreeDView } from './format-pane-view.js';
/** `ST_BevelPresetType`, in PowerPoint's gallery order. */
export declare const CHART_BEVEL_TYPES: readonly ['circle', 'relaxedInset', 'cross', 'coolSlant', 'angle', 'softRound', 'convex', 'slope', 'divot', 'riblet', 'hardEdge', 'artDeco'];
/** The 3-D Format section for an element with `threeD` as its current 3-D settings. */
export declare function threeDSection(threeD: ChartFormatThreeDView): ChartFormatSection;
