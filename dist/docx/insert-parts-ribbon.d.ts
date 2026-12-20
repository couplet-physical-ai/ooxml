import { type GlossaryEntry } from 'ooxml-core/docx';
import type { RibbonAction } from './ribbon-action.js';
export declare function quickPartsMenuAction(value: string): RibbonAction;
/**
 * Adds Quick Parts and Signature Line to the Insert tab's Text group, wires the Media group's
 * Online Video command, and adds the gallery designs to the Header and Footer menus. Called once,
 * after the ribbon is built; calling it again does nothing.
 */
export declare function mountInsertParts(root: HTMLElement): Promise<void>;
/**
 * Shows Online Video only when the host has named video sites to embed, and lists the document's
 * Quick Parts gallery entries at the top of the Quick Parts menu.
 */
export declare function syncInsertParts(toolbar: HTMLElement, glossary: readonly GlossaryEntry[] | undefined, videoHosts: readonly string[], shared?: readonly GlossaryEntry[], canSign?: boolean): void;
