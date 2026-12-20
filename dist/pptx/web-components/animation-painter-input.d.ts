export declare const ANIMATION_PAINTER_SCOPE = "[data-pptx-theme-root]";
/** Recognize a canvas tap even if the binding replaces the shape node when selecting it. */
export declare function connectAnimationPainterInput(root: HTMLElement, actions: {
    isArmed: () => boolean;
    apply: (id: string) => void;
    cancel: () => void;
}): () => void;
//# sourceMappingURL=animation-painter-input.d.ts.map