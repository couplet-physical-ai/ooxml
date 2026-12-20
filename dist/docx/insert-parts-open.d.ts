import type { EditorCore } from './editor-core.js';
import type { InsertPartsKind, RibbonAction } from './ribbon-action.js';
import './locales/insert-parts-translations.js';
/** Every Quick Parts, Signature Line, Online Video and header or footer design command. */
export declare function insertPartsAction(core: EditorCore, action: Extract<RibbonAction, {
    type: 'insertParts' | 'quickPart' | 'headerFooter' | 'headerFooterRemove' | 'headerFooterEdit';
}>, opener?: HTMLElement): Promise<void>;
/** Opens one of the Quick Parts, Signature Line or Online Video dialogs, creating it on first use. */
export declare function openInsertParts(core: EditorCore, kind: InsertPartsKind, opener?: HTMLElement): Promise<void>;
/** Insert > Header or Footer > a gallery design, or Remove, for the section holding the caret. */
export declare function changeHeaderFooterDesign(core: EditorCore, action: Extract<RibbonAction, {
    type: 'headerFooter' | 'headerFooterRemove';
}>): Promise<void>;
