/**
 * The catalogue of Table Design > Borders: PowerPoint's twelve entries, the edges each draws and
 * its menu icon.
 *
 * @module render/ribbon-galleries/table-border-entries
 */
export type Side = 'Top' | 'Bottom' | 'Left' | 'Right';
export type EdgeClass = 'outsideTop' | 'outsideBottom' | 'outsideLeft' | 'outsideRight' | 'insideH' | 'insideV';
export type TableBorderId = 'noBorder' | 'allBorders' | 'outsideBorders' | 'insideBorders' | 'topBorder' | 'bottomBorder' | 'leftBorder' | 'rightBorder' | 'insideHorizontalBorder' | 'insideVerticalBorder' | 'diagonalDownBorder' | 'diagonalUpBorder';
export interface BorderEntry {
    id: TableBorderId;
    label: string;
    edges: readonly EdgeClass[];
    diagonal?: 'Down' | 'Up';
    /** Tile path in a 20 x 20 box, drawn over a dotted 2 x 2 grid. */
    path: string;
}
export declare const BORDER_ENTRIES: readonly BorderEntry[];
/** A fixed tile from the catalogue path; never built from document text. */
export declare function borderTile(entry: BorderEntry): string;
//# sourceMappingURL=table-border-entries.d.ts.map