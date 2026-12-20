import type { EditorView } from 'prosemirror-view';
export type DropCapStyle = 'none' | 'drop' | 'margin';
export interface DropCapOptions {
    lines: number;
    distanceTwips?: number;
    fontFamily?: string;
}
/** Current frame settings, or the body font for a new initial. */
export declare function readDropCap(view: EditorView): {
    style: DropCapStyle;
    lines: number;
    distanceTwips: number;
    fontFamily: string;
} | undefined;
/**
 * Insert > Drop Cap. Like Word, the first letter of the paragraph moves into its own frame
 * paragraph (`w:framePr`) placed before it; None folds the letter back. Choosing a style on a
 * paragraph that already has a frame only restyles the frame.
 */
export declare function setDropCap(view: EditorView, style: DropCapStyle, options?: DropCapOptions): boolean;
