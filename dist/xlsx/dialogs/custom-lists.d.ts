import { type CellRange, type Worksheet } from 'ooxml-core/xlsx';
/** The saved user lists, oldest first. */
export declare const userSortLists: () => string[][];
/** Saves a list unless an equal one exists; returns its index among the user lists. */
export declare function saveUserSortList(items: readonly string[]): number;
/** Replaces the user list at `index` with `items` (rename/edit); returns false if invalid. */
export declare function updateUserSortList(index: number, items: readonly string[]): boolean;
/** Deletes the user list at `index`; returns false if out of range. */
export declare function deleteUserSortList(index: number): boolean;
/** Extracts non-empty cell values from `range` in row-major order for Custom Lists import. */
export declare function importSortListFromRange(sheet: Worksheet, range: CellRange): string[];
/** Forgets every user list (tests, and a reset). */
export declare function clearUserSortLists(): void;
