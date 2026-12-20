import type { ChartFormatSection, ChartFormatTab } from './format-pane-types.js';
import type { ChartFormatTextView } from './format-pane-view.js';
/** The Text Options tabs, in PowerPoint's order. */
export declare function chartTextTabs(): ChartFormatTab[];
/** The sections of Text Options tab `tab`. */
export declare function textOptionsSections(text: ChartFormatTextView, tab: 'textFill' | 'textEffects' | 'textBox'): ChartFormatSection[];
