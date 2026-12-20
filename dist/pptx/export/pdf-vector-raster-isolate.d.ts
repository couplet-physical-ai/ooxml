/**
 * The DOM-free half of drawing one element of a styled stage clone on its own (see
 * `pdf-vector-raster-batch.ts`): only the target is visible (with its descendants for a `subtree`
 * picture), over a transparent background. A clone with every computed style inlined has no
 * inheritance left to work that out, so the answer is computed here for every element and
 * written into the serialised clone explicitly. A subtree the picture shows none of is left out
 * of its markup where that cannot move anything (see `pdf-vector-raster-template.ts`).
 */
import type { IsolatedRasterMode } from './pdf-vector-raster.js';
/** Elements in document order (a parent before its children), as a styled clone holds them. */
export interface IsolatedVisibilityTree {
    /** Index of each element's parent element, `-1` for the root (the stage). */
    parents: readonly number[];
    /** Each element's own computed `visibility` as inlined on the clone (`''` when it has none). */
    visibility: readonly string[];
    /**
     * The `visibility` each live element declares in its own `style` attribute (`''` for none):
     * inside a `subtree` target a declared value beats inheritance.
     */
    declared: readonly string[];
}
/**
 * The serialised clone as a template: `chunks[k]` precedes `ops[k]`, and the last chunk follows
 * the last op. A `style` op is a slot at the end of element `style`'s style attribute; `open` and
 * `close` bracket the markup of an element whose subtree may be left out.
 */
export interface IsolatedTemplate extends IsolatedVisibilityTree {
    /** Whether element `i`'s subtree may be left out of a picture that shows none of it. */
    prunable: readonly boolean[];
    chunks: readonly string[];
    ops: readonly IsolatedTemplateOp[];
}
export type IsolatedTemplateOp = {
    kind: 'style';
    element: number;
}
/** `end` is the index of the matching `close` op. */
 | {
    kind: 'open';
    element: number;
    end: number;
} | {
    kind: 'close';
    element: number;
};
/** What draws only the shadow of an element's own text (as `rasterizeIsolated` sets it). */
export declare const SHADOW_ONLY_DECLARATIONS: readonly string[];
/**
 * The `visibility` of every element when only element `target` is drawn, `mode` as
 * `rasterizeIsolated` draws it: everything outside the target is hidden, whatever it declares,
 * and so (for `self` and `shadow`) is everything inside it. In a `subtree` picture the target's
 * descendants keep what the cascade gives them: a value an element's own `style` declares, or a
 * stylesheet value (an inlined value differing from its parent's), else its parent's new value.
 */
export declare function isolatedVisibilities(tree: IsolatedVisibilityTree, target: number, mode: IsolatedRasterMode): string[];
export interface IsolatedMarkupOptions {
    /** `false` keeps every subtree (to check that leaving them out changes nothing). */
    prune?: boolean;
    /**
     * The declarations a `shadow` picture gives its target, `!important` each; the capture's own
     * overrides ({@link SHADOW_ONLY_DECLARATIONS}) when omitted.
     */
    shadowStyle?: string;
}
/** The serialised clone with only `target` shown the way `mode` draws it. */
export declare function isolatedMarkup(template: IsolatedTemplate, target: number, mode: IsolatedRasterMode, options?: IsolatedMarkupOptions): string;
//# sourceMappingURL=pdf-vector-raster-isolate.d.ts.map