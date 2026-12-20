import type { EditorContext } from 'ooxml-core/xlsx/ui';
export { absoluteReference, nameForRange, parseSheetReference, resolveNameBox, } from 'ooxml-core/xlsx/ui';
export declare function mountFormulaBar(ctx: EditorContext, container: HTMLElement): () => void;
