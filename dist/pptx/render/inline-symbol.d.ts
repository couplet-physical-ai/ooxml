export declare function isChoosingInlineSymbol(editor: HTMLElement | null | undefined): boolean;
/** Ribbon pointer interactions should leave the caret intact until the dialog takes focus. */
export declare function preserveInlineSymbolCaret(event: Event, doc: Document): void;
export declare function captureInlineSymbolCaret(doc: Document): ((symbol?: string) => boolean) | undefined;
//# sourceMappingURL=inline-symbol.d.ts.map