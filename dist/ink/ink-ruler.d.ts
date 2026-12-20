import { type TemplateResult } from 'lit';
export interface InkPoint {
    x: number;
    y: number;
}
/** Height of the ruler's body, and how near its edge a stroke must begin to follow it. */
export declare const RULER_WIDTH = 48;
export declare const RULER_SNAP = 16;
export declare class InkRuler {
    #private;
    angle: number;
    center: InkPoint | undefined;
    length: number;
    /** The ends of the drawing edge. */
    edge(): [InkPoint, InkPoint];
    /** Whether a stroke begun at `point` follows the edge. */
    near(point: InkPoint): boolean;
    /** `point` moved onto the edge (kept within its ends). */
    snap<T extends InkPoint>(point: T): T;
    rotate(by: number): void;
    moveTo(point: InkPoint): void;
    /** Places a ruler shown for the first time in the middle of what is visible of `box`. */
    place(visible: {
        x: number;
        y: number;
        width: number;
        height: number;
    }): void;
    /**
     * Arrow keys move the ruler (Ctrl by a pixel), Shift with an arrow rotates it a degree (with
     * Ctrl fifteen). True when the key was the ruler's.
     */
    key(event: KeyboardEvent): boolean;
    /** The mouse wheel turns the ruler a degree a notch (Shift: fifteen). */
    wheel(event: WheelEvent): void;
    /** The ruler's accessible name, with its angle. */
    label(locale: string | undefined): string;
    /** The ruler drawn at `scale`, its edge on top of its body (before rotation). */
    render(scale: number, locale: string | undefined, handlers: {
        keydown: (event: KeyboardEvent) => void;
        wheel: (event: WheelEvent) => void;
    }): TemplateResult;
}
