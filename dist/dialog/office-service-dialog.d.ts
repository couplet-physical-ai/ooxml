import { type OfficeUiDialog } from './dialog.js';
export type OfficeServiceText = (label: string) => string;
export declare function showOfficeServiceDialog(host: HTMLElement | ShadowRoot, heading: string, closeLabel: string): OfficeUiDialog;
export declare function officeServiceLink(doc: Document, label: string, url: string): HTMLAnchorElement;
