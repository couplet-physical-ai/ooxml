import type { PptxComment } from 'ooxml-core/pptx';
import type { CanvasSize } from '../index.js';
import type { Translator } from '../i18n/translator.js';
/**
 * Append the numbered comment marker dots to a slide stage (Vanilla port of
 * React's `canvas/CommentMarkersOverlay.tsx` / Vue's
 * `CommentMarkersOverlay.vue`). The descriptors (position clamped to the
 * slide or a 4-column grid fallback, 1-based numbering, and the
 * `"<author>: <text>"` tooltip) come from the shared `buildCommentMarkers`,
 * so the dots match every other binding.
 *
 * The overlay lives INSIDE the stage (the `aria-roledescription="slide"`
 * region, the framework-neutral e2e hook), authored in raw slide coordinates
 * so the stage's CSS scale applies exactly once. The stage is rebuilt on
 * every store change, so the dots track the comment model with no
 * subscription of their own.
 */
export declare function appendCommentMarkers(doc: Document, stage: HTMLElement, comments: readonly PptxComment[], canvasSize: CanvasSize, t: Translator, onMarkerClick?: (commentId: string) => void): void;
//# sourceMappingURL=comment-markers.d.ts.map