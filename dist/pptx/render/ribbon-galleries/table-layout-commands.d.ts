import type { RibbonGalleryModule } from './gallery-module.js';
import type { RibbonGalleryId } from './gallery-types.js';
/** Gallery ids that are Table Layout command buttons. */
export type TableLayoutCommandGalleryId = Extract<RibbonGalleryId, 'tableViewGridlines' | 'tableDeleteRows' | 'tableDeleteColumns' | 'tableInsertAbove' | 'tableInsertBelow' | 'tableInsertLeft' | 'tableInsertRight' | 'tableMergeCells' | 'tableSplitCells' | 'tableDistributeRows' | 'tableDistributeColumns' | 'tableAlignLeft' | 'tableAlignCenter' | 'tableAlignRight' | 'tableAlignTop' | 'tableAlignMiddle' | 'tableAlignBottom' | 'tableSize' | 'tableArrange'>;
/** The Table Layout command entries, keyed by gallery id, for the registry. */
export declare const TABLE_LAYOUT_COMMAND_MODULES: Record<TableLayoutCommandGalleryId, RibbonGalleryModule>;
//# sourceMappingURL=table-layout-commands.d.ts.map