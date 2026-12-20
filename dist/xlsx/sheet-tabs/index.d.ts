import type { EditorContext } from 'ooxml-core/xlsx/ui';
export { dropTarget, slotAt } from './drag.js';
export { visibleSheetIndices } from './render.js';
export declare function mountSheetTabs(ctx: EditorContext, container: HTMLElement): () => void;
