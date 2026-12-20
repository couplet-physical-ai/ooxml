/**
 * The PowerPoint-style media control bar of the authoring canvas.
 *
 * PowerPoint's Normal view paints no transport on a video or audio shape at
 * rest (and a static export shows none); a bar with play/pause, a scrubber and
 * a volume toggle appears BELOW the shape while it is selected or hovered. The
 * bar is a sibling of the media element, not Chrome's own `controls`, so a
 * click on the picture still selects or moves the shape and a click on the bar
 * plays the clip without ever reaching the select/move gesture.
 *
 * One imperative helper serves all five bindings: each hands it the element's
 * host box and the `<video>`/`<audio>` it already renders, plus whether the
 * element is selected, and disposes it with the component. A renderer that
 * drops whole stages instead of components (the shared DOM renderer) retires
 * them with {@link disposeMediaControlBars}.
 */
import { type MediaSurface } from './media-playback.js';
/**
 * Whether the authoring canvas offers the control bar: only on the editable
 * stage. A show and a still of a slide never carry one, and the reading view
 * keeps the browser's native transport instead.
 */
export declare function mediaControlBarEnabled(surface: MediaSurface & {
    reading?: boolean;
}): boolean;
/** Whether the bar shows right now: selected or hovered, never at rest. */
export declare function mediaControlBarVisible(state: {
    selected: boolean;
    hovered: boolean;
}): boolean;
export interface MediaControlBar {
    /** The bar element (hidden at rest). */
    readonly element: HTMLElement;
    setSelected(selected: boolean): void;
    dispose(): void;
}
export interface MediaControlBarOptions {
    /** Translator; uses `pptx.media.play`, `pptx.media.pause` and `pptx.media.volume`. */
    t: (key: string) => string;
    selected?: boolean;
}
/**
 * Dispose every control bar in `root` (itself included). Each bar listens on its document, so a
 * stage that is dropped without this keeps its whole DOM alive and keeps measuring on every
 * pointer move.
 */
export declare function disposeMediaControlBars(root: Element): void;
export declare function attachMediaControlBar(host: HTMLElement, media: HTMLMediaElement, options: MediaControlBarOptions): MediaControlBar;
//# sourceMappingURL=media-control-bar.d.ts.map