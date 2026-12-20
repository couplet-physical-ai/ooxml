import type { EditorContext } from 'ooxml-core/xlsx/ui';
export declare const SYMBOL_SUBSETS: ReadonlyArray<readonly [id: string, label: string, chars: string[]]>;
export declare const codeOf: (ch: string) => string;
/** Inserts `symbol` at the editing selection or begins an edit in the active cell. */
export declare function insertSymbol(ctx: EditorContext, symbol: string, caret?: {
    field: HTMLTextAreaElement;
    start: number;
    end: number;
    text: string;
} | undefined): void;
export declare function openSymbol(ctx: EditorContext): Promise<string | undefined>;
