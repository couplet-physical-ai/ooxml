import type { OfficeOptionCategory, OfficeOptionControl } from '../dialog/options-dialog.js';
export declare const MAX_RECOVER_MINUTES = 120;
export declare const DEFAULT_RECOVERY_OPTIONS: {
    autoRecover: boolean;
    autoRecoverMinutes: number;
};
export declare function recoverMinutes(value: unknown, fallback: number): number;
export declare function recoveryControls(t: (text: string) => string): OfficeOptionControl[];
export declare function recoveryCategory(t: (text: string) => string): OfficeOptionCategory;
