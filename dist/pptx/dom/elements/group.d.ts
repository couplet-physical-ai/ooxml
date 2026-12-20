import type { ElementRenderer } from '../types.js';
/**
 * Renderer for `group` elements: an absolutely positioned container that
 * recurses into `children` through the registry (so custom renderers apply
 * inside groups too). Children painted with `a:grpFill` inherit the fill of the
 * nearest enclosing group that has one.
 */
export declare const renderGroupElement: ElementRenderer;
//# sourceMappingURL=group.d.ts.map