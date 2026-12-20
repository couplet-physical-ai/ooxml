import type { OfficeServiceText } from './office-service-dialog.js';
import type { OfficeOptionCategory, OfficeOptionSection } from './options-dialog.js';
export declare function addInOptionsSection(locale: string, open?: () => void): OfficeOptionSection;
export declare function addInOptionsCategory(locale: string, t: OfficeServiceText, open?: () => void): OfficeOptionCategory;
