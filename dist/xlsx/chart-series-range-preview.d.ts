import { type ChartObject, type ChartViewModel } from 'ooxml-core/xlsx';
import type { EditorContext } from 'ooxml-core/xlsx/ui';
import type { createGradientStopTrack } from '../form/gradient-stop-track.js';
import type { ChartFillBinding } from './chart-fill-binding.js';
export type GradientParameter = 'position' | 'brightness' | 'transparency';
/** Core computes the temporary gradient; only UI paint changes until the range commits. */
export declare function seriesRangePreview(ctx: EditorContext, chart: ChartObject, view: ChartViewModel, series: ReturnType<ChartFillBinding['key']>, stop: number, drawing: number, track: ReturnType<typeof createGradientStopTrack>, color: HTMLButtonElement, valid: () => boolean, binding: ChartFillBinding): (property: GradientParameter, value: number | undefined) => void;
