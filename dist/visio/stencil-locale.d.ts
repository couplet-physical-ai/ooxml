import { type VisioLocale } from './ribbon-locale.js';
export declare function loadStencilStrings(): Promise<void>;
export declare function translateStencilText(pane: HTMLElement, text: string): string;
export declare function stencilText(locale: VisioLocale, text: string): string;
