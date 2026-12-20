/**
 * Table view preferences: what the editing canvas shows of a table without changing the deck.
 * View Gridlines (Table Layout > Table) is the first. A viewer keeps one store for its life, passes
 * it to the galleries as `RibbonGalleryContext.tableView` and mirrors it onto its root with
 * {@link bindTableViewOptions}; a shared stylesheet draws the lines from that attribute, in the
 * editing canvas only (never in an export, a print or the slide show).
 *
 * @module render/ribbon-galleries/table-view-options
 */
/** Root attribute the editor stylesheet reads: `on` while View Gridlines is switched on. */
export declare const TABLE_GRIDLINES_ATTRIBUTE = "data-pptx-table-gridlines";
/** A viewer's table view preferences: read, replace and watch them. */
export interface TableViewOptionsStore {
    gridlines(): boolean;
    setGridlines(on: boolean): void;
    subscribe(listener: () => void): () => void;
}
/** A viewer's table view preferences, starting with the gridlines hidden. */
export declare function createTableViewOptions(initialGridlines?: boolean): TableViewOptionsStore;
/**
 * Mirror the store onto `root` (the viewer's editor root) and keep it there; returns the unbind.
 * Nothing is written to the deck: the attribute lives on the host element only.
 */
export declare function bindTableViewOptions(store: TableViewOptionsStore, root: Element): () => void;
//# sourceMappingURL=table-view-options.d.ts.map