import { type OfficeServiceText } from '../dialog/office-service-dialog.js';
export declare function microsoftFormsResponseUrl(value: string): string | undefined;
/** Collect a response link without fetching it or placing third-party content in the editor. */
export declare function pickMicrosoftForm(host: HTMLElement | ShadowRoot, t: OfficeServiceText): Promise<{
    title: string;
    url: string;
} | undefined>;
