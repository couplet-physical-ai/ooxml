import type { InkCoordinate, InkTools } from 'ooxml-core/drawingml';
/** The replay timing of the core (`loadInkTools`, or PowerPoint's own editor entry). */
export type InkReplayTiming = Pick<InkTools, 'inkReplayProgress' | 'slideInkReplayTimeline'>;
/**
 * Ink Replay, shared by PowerPoint, Word and Excel: strokes redrawn in the order and at the pace
 * they were drawn (their recorded times, else one after another) on an SVG overlay the product
 * places over its surface. The product hides the ink it replays and disposes the replay to
 * show it again.
 */
export interface InkReplayStroke {
    /** The stroke's points in the overlay's coordinates. */
    points: readonly InkCoordinate[];
    style: {
        color: string;
        width: number;
        opacity: number;
        pointTimestamps?: readonly number[] | undefined;
        startTimestamp?: number | undefined;
        durationMs?: number | undefined;
    };
}
export interface InkReplay {
    toggle(): void;
    seek(time: number): void;
    dispose(): void;
}
/**
 * Builds the replay of `strokes` on `svg` (which `dispose` removes); `onUpdate` follows the
 * playhead for a seek bar. Undefined when there is nothing to replay or no window to animate in.
 */
export declare function createInkReplay(svg: SVGSVGElement, strokes: readonly InkReplayStroke[], onUpdate: (time: number, duration: number, playing: boolean) => void, { inkReplayProgress, slideInkReplayTimeline }: InkReplayTiming): InkReplay | undefined;
