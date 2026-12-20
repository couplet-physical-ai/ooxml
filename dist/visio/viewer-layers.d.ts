export { hasVisibleShapeContent } from 'ooxml-core/visio/ui';
import { type VisioDocument, type VisioShape } from 'ooxml-core/visio';
/** UI limits. Visibility semantics and shape traversal remain in ooxml-core. */
export declare const VIEWER_LAYER_LIMITS: Readonly<{
    overrides: 25000;
    controls: 200;
}>;
export interface LayerVisibilityOverride {
    /** The source page owning the layer, including background pages. */
    readonly pageId: string;
    readonly layerId: string;
    readonly visible: boolean;
}
export declare const EMPTY_LAYER_OVERRIDES: readonly LayerVisibilityOverride[];
/** Validate before allocating indexes; never expose mutable maps as viewer state. */
export declare function layerOverrideMaps(model: VisioDocument | null, overrides: readonly LayerVisibilityOverride[]): Map<string, Map<string, boolean>>;
/** The overrides whose page and layer `model` still has; the same list when all of them do. */
export declare function survivingOverrides(model: VisioDocument, overrides: readonly LayerVisibilityOverride[]): readonly LayerVisibilityOverride[];
export declare function documentVisibility(model: VisioDocument | null, overrides?: readonly LayerVisibilityOverride[]): WeakMap<VisioShape, boolean>;
export declare function visibleSelection(model: VisioDocument | null, pageIndex: number, selection: {
    readonly id: string;
    readonly pageId?: string;
} | null, visible: WeakMap<VisioShape, boolean>): boolean;
