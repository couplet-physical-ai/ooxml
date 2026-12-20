import type { Block, Paragraph, Table } from 'ooxml-core/docx';
/** The element at `index`, failing the test with a clear message when the list is too short. */
export declare function at<T>(list: ArrayLike<T>, index: number): T;
/** Asserts a value is present (not undefined/null) and returns it with a narrowed type. */
export declare function must<T>(value: T | null | undefined, what?: string): T;
/** The paragraph block at `index`, failing the test when it is missing or is a table. */
export declare function paragraphAt(blocks: readonly Block[], index: number): Paragraph;
/** The table block at `index`, failing the test when it is missing or is a paragraph. */
export declare function tableAt(blocks: readonly Block[], index: number): Table;
/**
 * A button of the title bar's Quick Access strip ("Save", "Undo", "Redo"). The strip is drawn by
 * the shared `office-ui-title-bar`, inside its own shadow root, once that element has rendered.
 */
export declare function quickAccessButton(editor: {
    shadowRoot: ShadowRoot | null;
}, label: string): Promise<HTMLButtonElement>;
/** The shadow root of the shared ribbon in `scope`, after it has rendered its tabs. */
export declare function ribbonShadow(scope: ParentNode): Promise<ShadowRoot>;
/** The rendered button of ribbon tab `key` ("home", "insert", "table"...). */
export declare function ribbonTab(scope: ParentNode, key: string): Promise<HTMLButtonElement>;
/** The tab buttons, in order. */
export declare function ribbonTabs(scope: ParentNode): Promise<HTMLButtonElement[]>;
/** The File button of the shared ribbon. */
export declare function ribbonFile(scope: ParentNode): Promise<HTMLButtonElement>;
