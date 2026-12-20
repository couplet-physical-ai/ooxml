/**
 * The host's handwriting recognizer for Ink to Math (Word, Excel and PowerPoint) and Word's Ink
 * Equation. None is built in, and none is set by default: a host that sets one here gets it in
 * every product at once (PowerPoint's `configurePptxDraw({ recognizeMath })` still overrides it
 * for one viewer). The products call it only when the user asks to convert ink, with the strokes
 * alone: each stroke's X/Y points in CSS pixels of the surface they were written on (y down), and
 * nothing of the document. It resolves to LaTeX, or undefined when nothing was recognized, and
 * should stop when `signal` aborts (the user cleared, closed or wrote more).
 */
export type InkMathStrokes = ReadonlyArray<ReadonlyArray<Readonly<{
    x: number;
    y: number;
}>>>;
export type InkMathRecognizer = (strokes: InkMathStrokes, signal: AbortSignal) => Promise<string | undefined>;
/**
 * Sets the recognizer every product's Ink to Math uses (undefined removes it, which disables the
 * commands again). Returns a function that removes this recognizer if it is still the one set.
 */
export declare function setInkMathRecognizer(recognizer: InkMathRecognizer | undefined): () => void;
/** The recognizer the host set, if any. */
export declare function inkMathRecognizer(): InkMathRecognizer | undefined;
/** Calls `listener` whenever the recognizer is set or removed; returns the unsubscribe. */
export declare function onInkMathRecognizerChange(listener: () => void): () => void;
