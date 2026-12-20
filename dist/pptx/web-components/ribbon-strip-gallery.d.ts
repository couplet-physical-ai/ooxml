/**
 * PowerPoint's "More" button on an in-ribbon gallery (Transitions, Animations): it drops the
 * whole gallery down over the ribbon as a grid of every tile, rather than paging the one-row
 * strip sideways. The same tile buttons are shown, so their state, labels and handlers stay
 * as they are: the strip itself becomes the drop-down while `data-expanded` is set on the
 * gallery (the styles lay it out as a wrapping grid). Escape, a press outside, a resize or a
 * pick closes it.
 */
export interface StripGalleryExpander {
    readonly isOpen: boolean;
    close(focusMore?: boolean): void;
}
export declare function attachStripGalleryExpander(gallery: HTMLElement, strip: HTMLElement, more: HTMLButtonElement): StripGalleryExpander;
/** The expanded look shared by both galleries: the strip as a wrapping drop-down grid. */
export declare const STRIP_GALLERY_EXPANDED_CSS = "\n.gallery[data-expanded] .strip { position:fixed; z-index:1300; box-sizing:border-box; flex-wrap:wrap; align-content:flex-start; overflow-x:hidden; overflow-y:auto; padding:4px; border:1px solid var(--pptx-border,#374151); border-radius:4px; background:var(--pptx-popover,var(--pptx-card,#1f1f2e)); color:var(--pptx-popover-foreground,var(--pptx-foreground,#f8fafc)); box-shadow:0 8px 24px #0005; scroll-snap-type:none; }\n.gallery[data-expanded] .more { background:var(--pptx-accent,#33334d); }\n@media (forced-colors: active) { .gallery[data-expanded] .strip { border-color:ButtonText; } }\n";
//# sourceMappingURL=ribbon-strip-gallery.d.ts.map