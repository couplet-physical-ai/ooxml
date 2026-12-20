import type { VisioParagraph, VisioTabStop, VisioText } from 'ooxml-core/visio';
import { type TextLayoutBudget, type MeasureText, type TextLine } from './text-layout.js';
export interface PositionedLine extends TextLine {
    x: number;
    y: number;
    availableWidth: number;
    align: VisioParagraph['horizontalAlign'];
    direction: 'ltr' | 'rtl';
    last: boolean;
    bullet?: NonNullable<VisioParagraph['bullet']> & {
        x: number;
    };
    /** The paragraph's tab stops and the edge their positions are measured from. */
    tabs?: {
        stops: VisioTabStop[];
        origin: number;
    };
}
export interface ParagraphLayout {
    lines: PositionedLine[];
    height: number;
}
export declare function layoutParagraphs(text: VisioText, measure?: MeasureText, budget?: TextLayoutBudget): ParagraphLayout;
