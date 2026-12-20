import type { PptxElement, ShapeStyle } from 'ooxml-core/pptx';
/**
 * Build the mirrored CONTENT painted inside a `pptxv-reflection` wrapper (see
 * `shape-filter-defs.ts`'s `renderReflectionOverlay`): the element's own fill,
 * outline, text body and - for a group - its children, not just its resolved
 * fill the way `-webkit-box-reflect` and this app's earlier reflection
 * wrapper both only ever managed.
 *
 * Reuses the SAME pure style builders and DOM assemblers the element's real
 * render uses (`getShapeFillStrokeStyle`, `getTextBlockStyle`,
 * `buildParagraphs`, `renderTextBlock`, plus the other `shape-filter-defs.ts`
 * overlays), so the mirror never drifts from what is actually on screen.
 * Everything here is `aria-hidden`/inert: no `data-element-id`, no
 * interactive handlers, no text-build `elementId` (what a live animation
 * keys off), so a mirror never doubles up in accessibility, hit-testing,
 * collaboration or selection code that counts or targets elements by id.
 *
 * @param suppressOwnReflection - `true` only when this call is building the
 *   mirror FOR `element` itself (from `renderReflectionOverlay`), so its own
 *   content must not also grow another nested mirror of itself. `false`
 *   (the default) for every recursive descendant, so a child (or nested
 *   group) that carries its OWN `a:reflection` still shows it.
 */
export declare function buildReflectionMirrorContent(doc: Document, element: PptxElement, mediaDataUrls: ReadonlyMap<string, string>, parentGroupFill?: ShapeStyle, suppressOwnReflection?: boolean): HTMLElement;
//# sourceMappingURL=reflection-mirror-content.d.ts.map