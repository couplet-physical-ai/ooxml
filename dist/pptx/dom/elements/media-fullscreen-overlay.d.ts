import type { MediaPptxElement } from 'ooxml-core/pptx';
import type { CssStyleMap } from '../../index.js';
import type { ElementRenderContext } from '../types.js';
/**
 * Wires the fullScrn overlay onto a mounted `<video>`/`<audio>`: on `play` it
 * spreads the shared overlay style over the container and shows the shared
 * stop button; on `pause`/`ended` it reverts both. Exported for direct
 * testing.
 */
export declare function wireMediaFullscreenOverlay(doc: Document, container: HTMLElement, mediaNode: HTMLMediaElement, element: MediaPptxElement, context: ElementRenderContext, baseStyle: CssStyleMap): void;
//# sourceMappingURL=media-fullscreen-overlay.d.ts.map