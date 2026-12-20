import type { ElementRenderer } from '../types.js';
/**
 * Opt-in 3D SmartArt renderer (gated on `context.smartArt3D`, threaded from
 * `PptxViewerOptions.smartArt3D`; see `smartart.ts` for the dispatch). The
 * flat SVG renders first and becomes the slotted fallback of a shared
 * `<pptx-three-view>`, which loads `three`, draws the diagram through the one
 * page-wide WebGL context and keeps the SVG when it cannot. A diagram with
 * nothing to draw stays plain SVG. Mirrors React's `SmartArt3DView.tsx`.
 *
 * Active font-style emphasis (`context.presentationStates`) reaches the
 * scene's canvas-drawn captions through the view's `textStyle`
 * (`animation-dom.ts` keeps it live during playback).
 *
 * Inline node editing: the SVG becomes the view's fallback, hidden once the
 * scene is up, so while the diagram is editable a second SVG sits over the
 * scene in the element's local frame with its paint hidden. Its
 * `[data-smartart-node-id]` groups still take the double-click, so the same
 * textarea editor as the 2D path (`smartart-editable.ts`) opens over the node,
 * as React and Vue do over their 3D scenes.
 */
export declare const renderSmartArt3DElement: ElementRenderer;
//# sourceMappingURL=smartart-3d.d.ts.map