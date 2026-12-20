import type { ChartFormatSection } from './format-pane-types.js';
import type { ChartFormatEffectsView, ChartFormatElementView } from './format-pane-view.js';
/** PowerPoint's "Outer: Offset Bottom Right" preset, what ticking Shadow applies. */
export declare const DEFAULT_CHART_SHADOW: {
    readonly color: '#000000';
    readonly transparency: 60;
    readonly blur: 4;
    readonly distance: 3;
    readonly angle: 45;
};
/** PowerPoint's "Glow: 5 point; Accent color 1" preset, with a neutral colour. */
export declare const DEFAULT_CHART_GLOW: {
    readonly color: '#4472C4';
    readonly transparency: 60;
    readonly radius: 5;
};
type Effects = ChartFormatEffectsView;
/** The Shadow section; field ids start with `${prefix}shadow.` (`text.` for Text Effects). */
export declare function shadowSection(prefix: string, shadow: Effects['shadow']): ChartFormatSection;
/** The Glow section; field ids start with `${prefix}glow.`. */
export declare function glowSection(prefix: string, glow: Effects['glow']): ChartFormatSection;
/** The Effects tab's sections. */
export declare function effectsSections(view: ChartFormatElementView): ChartFormatSection[];
export {};
