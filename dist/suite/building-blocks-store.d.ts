import type { WordBuildingBlocksStore } from '../docx/building-blocks-shared.js';
/**
 * Word's shared building blocks (Building Blocks.dotx) for one profile, in an IndexedDB database
 * of that name on this device. Without IndexedDB the entries last until the page closes. The
 * IndexedDB code (`building-blocks-idb.ts`) downloads on the first read or write.
 */
export declare function createBuildingBlocksStore(name: string): WordBuildingBlocksStore;
