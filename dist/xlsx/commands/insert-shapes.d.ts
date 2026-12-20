import { type EditorContext, type RibbonControl } from 'ooxml-core/xlsx/ui';
/**
 * The Shapes gallery. Its thumbnails are drawn with the preset geometry, which a workbook without a
 * shape has not loaded: until it has, the tiles show their names only, and the gallery loads it when
 * the pointer or focus first reaches it (`loadShapeSections`) and paints again.
 */
export declare function shapeSections(ctx: EditorContext): {
    title: string;
    columns: number;
    tileWidth: number;
    tileHeight: number;
    items: {
        id: string;
        label: string;
        preview?: string;
    }[];
}[];
/** Loads what the Shapes gallery draws its thumbnails with. */
export declare const loadShapeSections: () => Promise<void>;
/** The Shapes gallery control of the Insert and the Format tabs. */
export declare const shapeGallery: (command?: string) => RibbonControl;
export declare function insertShapeCommands(): import("ooxml-core/xlsx/ui").Command[];
