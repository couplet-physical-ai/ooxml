/**
 * PowerPoint's Bullet Library and Numbering Library (Home > Bullets /
 * Numbering drop-downs).
 *
 * Ground truth: `scripts/capture-effects-gallery-com.ps1` (slide 4) sets
 * `ParagraphFormat.Bullet.Type` / `.Font.Name` / `.Character` and
 * `.Bullet.Style` through COM and saves; the `a:buFont` (typeface, panose,
 * pitchFamily, charset) and `a:buChar` / `a:buAutoNum` below are that
 * capture. `preview` is only the tile's stand-in glyph, since a browser has
 * no Wingdings.
 *
 * @module render/ribbon-galleries/list-library-catalog
 */
export interface BulletFontSpec {
    typeface: string;
    panose: string;
    pitchFamily: number;
    charset: number;
}
export interface BulletLibrarySpec {
    key: string;
    label: string;
    char: string;
    font: BulletFontSpec;
    preview: string;
}
export declare const BULLET_LIBRARY: readonly BulletLibrarySpec[];
export declare const NUMBERING_LIBRARY: ReadonlyArray<{
    type: string;
    label: string;
}>;
//# sourceMappingURL=list-library-catalog.d.ts.map