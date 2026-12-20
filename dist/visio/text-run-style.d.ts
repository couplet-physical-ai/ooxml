import { type VisioTextRun } from 'ooxml-core/visio';
/** Displayed font size: super- and subscript runs shrink like Visio's defaults. */
export declare const runDisplaySize: (run: VisioTextRun) => number;
/** Baseline shift in text units, down-positive (the text group is y-down). */
export declare const runBaselineShift: (run: VisioTextRun) => number;
/** Displayed characters for Char.Case; the stored text keeps its own case. */
export declare function runDisplayText(text: string, run: Pick<VisioTextRun, 'textCase'>): string;
/**
 * A small-caps run as Visio draws it: capitals, the lowercase letters of the text at 0.8 of the
 * size (`sizePx` is the share of the run's size). Nothing for another run.
 */
export declare const runSmallCaps: (text: string, run: Pick<VisioTextRun, 'textCase'>) => import("ooxml-core/visio").SmallCapsRun[] | undefined;
/** Whether two runs draw identically, so wrapping may merge them. */
export declare const sameRunExtras: (a: VisioTextRun, b: VisioTextRun) => boolean;
