import type { Table } from 'ooxml-core/docx';
/**
 * A copy built from the structure of the table it was copied from keeps, where the editor shows
 * no node of its own (the cells a vertical merge covers, nested tables), that table's paragraph
 * and table ids: they get new ones, as the save refuses repeated ids. A cell's `sourceBlocks`
 * name its paragraphs by id, so a paragraph there takes the id its cell's paragraph now has.
 */
export declare function withOwnIds(copy: Table, source: Table, freshId: (prefix: string) => string): Table;
