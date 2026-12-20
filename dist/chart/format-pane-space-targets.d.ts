/**
 * The elements of a `ChartSpace` a Format pane (and a Format tab's Chart Elements list) can
 * target, captioned, in PowerPoint's picker order. Split from `format-pane-space` so a ribbon can
 * list them without loading the pane's views.
 *
 * @module chart/format-pane-space-targets
 */
import type { ChartFormatTarget, ChartSpace } from 'ooxml-core/chart';
import { type ChartFormatDescribe } from './format-pane-targets.js';
import type { ChartFormatTargetOption } from './format-pane-types.js';
/** Every element of `space` a pane can target. */
export declare function chartSpaceTargets(space: ChartSpace): ChartFormatTarget[];
/** The chart facts the captions need: axis orientation and series names. */
export declare function chartSpaceDescribe(space: ChartSpace): ChartFormatDescribe;
/** The captioned picker entries of `space`. */
export declare const chartSpaceTargetOptions: (space: ChartSpace) => ChartFormatTargetOption[];
