export declare const PICTURE_ADJUST_TILE: {
    width: number;
    height: number;
};
/** What a tile's preview does to the stock photo. */
export interface PictureAdjustPreview {
    /** CSS `filter` value (function list only, no `url()`). */
    css?: string;
    /** Duotone recolor: dark and light colours the luminance maps between. */
    duotone?: readonly [string, string];
    /** Black and white recolor: threshold in percent. */
    threshold?: number;
}
/** One tile: the stock photo under `preview`. `key` keeps filter ids unique per tile. */
export declare function pictureAdjustTileSvg(key: string, preview: PictureAdjustPreview): string;
//# sourceMappingURL=picture-adjust-tile-svg.d.ts.map