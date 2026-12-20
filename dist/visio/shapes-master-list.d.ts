import type { Master } from './stencil-catalog.js';
export declare function masterList(doc: Document, masters: readonly Master[], t: (text: string) => string): HTMLUListElement;
export declare function menuItem(doc: Document, command: string, label: string, checked?: boolean): HTMLElement;
