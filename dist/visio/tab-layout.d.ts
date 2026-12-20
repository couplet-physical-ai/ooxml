import { type VisioTextRun } from 'ooxml-core/visio';
import type { PositionedLine } from './paragraph-layout.js';
import { type MeasureText } from './text-layout.js';
export interface TabbedSegment {
    runs: VisioTextRun[];
    x: number;
}
/** Whether a line has a tab character to lay out. */
export declare const lineHasTab: (line: PositionedLine) => boolean;
/**
 * Splits a left-aligned line at its tab characters and places each part at the tab stop it
 * reaches (see `visioTabStarts`). The tab characters themselves are not drawn. A centred or
 * right-aligned line is laid out from its own start (Visio 16 measures the stops from there) and
 * the whole line then moves to its anchor; justified and distributed lines keep their single run
 * of text, as before.
 */
export declare function layoutTabbedLine(line: PositionedLine, measure?: MeasureText): TabbedSegment[] | undefined;
