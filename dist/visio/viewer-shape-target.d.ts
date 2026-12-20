import type { VisioShapeSelection } from 'ooxml-core/visio/ui';
/**
 * The shape a pointer selects, as in Visio: the first click on a group member selects the
 * outermost group; clicking again inside a selected group subselects one level deeper.
 * Additive clicks always use the outermost group.
 */
export declare function pointerShapeTarget(node: EventTarget | null, selected: readonly Pick<VisioShapeSelection, 'id'>[], additive?: boolean): SVGGElement | null;
