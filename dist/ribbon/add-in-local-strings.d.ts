import type { OfficeServiceText } from '../dialog/office-service-dialog.js';
export declare function addInLocale(locale: string): string;
export declare function localAddInText(locale: string, fallback: OfficeServiceText): OfficeServiceText;
export declare function permissionText(permission: string, t: OfficeServiceText): string;
