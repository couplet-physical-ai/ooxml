import { type ChartEditIntent, type ChartFormatTarget } from 'ooxml-core/chart';
import type { ChartFormatElementView } from './format-pane-view.js';
import type { ChartFormatFieldValue } from './format-pane-types.js';
/** Undefined means a basic field; null means an invalid or unsupported advanced request. */
export declare function chartAdvancedFieldIntent(view: ChartFormatElementView, target: ChartFormatTarget, field: string, value: ChartFormatFieldValue): ChartEditIntent | null | undefined;
