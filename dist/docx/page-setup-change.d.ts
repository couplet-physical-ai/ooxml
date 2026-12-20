import { type DocumentModel, type SectionProperties } from 'ooxml-core/docx';
import type { RibbonAction } from './ribbon-action.js';
export type PageSetupKey = Extract<RibbonAction, {
    type: 'page';
}>['key'];
/** The model with one Layout-tab page setting changed for section `index`. */
export declare function pageSetupChange(model: DocumentModel, index: number, section: SectionProperties, key: PageSetupKey, value: string): DocumentModel;
