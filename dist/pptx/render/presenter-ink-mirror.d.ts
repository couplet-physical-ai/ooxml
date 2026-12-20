import type { LaserPointerDotStyle } from './annotation-overlay.js';
import type { PresentationInkPoint, PresentationSnapshot } from './presentation-session-types.js';
/**
 * Stacking level of the mirrored ink and laser: just above the blackout sheet
 * ({@link PRESENT_BLACKOUT_Z}), so ink drawn on a blanked screen (PowerPoint's
 * blackboard) stays visible to the room, and below the captions (77).
 */
export declare const PRESENTER_MIRROR_Z: number;
/**
 * Attributes of the mirror's `<svg>`: stroke points are fractions scaled by
 * {@link presentationInkPath} into a `0 0 100 100` box stretched over the
 * slide, so the box must not preserve its aspect ratio.
 */
export declare const PRESENTER_MIRROR_SVG: {
    readonly viewBox: '0 0 100 100';
    readonly preserveAspectRatio: 'none';
};
/**
 * Inline style of the mirror's layer (the `<svg>`, and the box the laser dot is
 * placed in): it covers the slide box it is mounted in and never takes input.
 * camelCase keys, as {@link laserPointerDotStyle}.
 */
export type PresenterMirrorLayerStyle = {
    readonly position: 'absolute';
    readonly inset: '0';
    readonly width: '100%';
    readonly height: '100%';
    readonly zIndex: string;
    readonly pointerEvents: 'none';
    readonly overflow: 'visible';
};
export declare const PRESENTER_MIRROR_LAYER_STYLE: PresenterMirrorLayerStyle;
/** One mirrored stroke, ready to map onto a `<path>`. */
export interface PresenterInkMirrorPath {
    readonly id: string;
    /** Path data in the `0 0 100 100` viewBox. */
    readonly d: string;
    readonly stroke: string;
    /** Stroke width in CSS pixels (drawn with `vector-effect: non-scaling-stroke`). */
    readonly strokeWidth: number;
    readonly opacity: number;
}
/** Constant attributes of every mirrored `<path>`. */
export declare const PRESENTER_MIRROR_PATH: {
    readonly fill: 'none';
    readonly vectorEffect: 'non-scaling-stroke';
    readonly strokeLinecap: 'round';
    readonly strokeLinejoin: 'round';
};
/** What a mirror draws for one snapshot. */
export interface PresenterInkMirror {
    /** The strokes on the snapshot's slide; empty while Ctrl+M hides the markup. */
    readonly paths: readonly PresenterInkMirrorPath[];
    /** The laser dot's style (placed by fraction of the slide box), or null. */
    readonly laser: LaserPointerDotStyle | null;
}
/** The ink and laser a mirror of `snapshot` draws over its slide box. */
export declare function presenterInkMirror(snapshot: PresentationSnapshot): PresenterInkMirror;
/** The rectangle a pointer is measured against (a `DOMRect` fits). */
export interface PresenterInkRect {
    readonly left: number;
    readonly top: number;
    readonly width: number;
    readonly height: number;
}
/**
 * A pointer position as fractions of the rendered slide `rect` (clamped to the
 * slide). Measure against the slide box itself, never the pane or window around
 * it, or a letterboxed slide skews every point.
 */
export declare function presenterInkPoint(pointer: {
    readonly clientX: number;
    readonly clientY: number;
}, rect: PresenterInkRect): PresentationInkPoint;
export interface PresenterInkInputDeps {
    /** The presenter session snapshot as it is now. */
    getSnapshot(): PresentationSnapshot;
    /** Merge a patch into the session snapshot (it is sent to the audience). */
    update(patch: Partial<PresentationSnapshot>): void;
    /** Stroke id factory; defaults to `crypto.randomUUID` or a sequence. */
    createId?(): string;
}
/** Pointer input of the presenter console's current-slide pane. */
export interface PresenterInkInput {
    /**
     * Pointer down at `point` (slide fractions). Returns true when the press
     * starts a stroke the binding should capture the pointer for.
     */
    pointerDown(point: PresentationInkPoint): boolean;
    /** Pointer move; `buttons` is the event's `buttons` mask (1 = primary held). */
    pointerMove(point: PresentationInkPoint, buttons: number): void;
    /** Pointer up or cancel: ends the stroke. */
    pointerUp(): void;
}
/**
 * The presenter console's ink capture: the armed tool in the snapshot's
 * `pointer` decides what a press does. The pen and highlighter draw a stroke on
 * the snapshot's slide (the shared show widths), the eraser removes strokes
 * near the point, and the laser moves the mirrored dot. Every change goes
 * through `update`, so the audience display mirrors it.
 */
export declare function createPresenterInkInput(deps: PresenterInkInputDeps): PresenterInkInput;
//# sourceMappingURL=presenter-ink-mirror.d.ts.map