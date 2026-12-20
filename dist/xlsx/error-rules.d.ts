import { type ErrorRule } from 'ooxml-core/xlsx';
/** The localStorage key for the enabled Error Checking rules (JSON array of `ErrorRule`). */
export declare const ERROR_RULES_KEY = "ooxml.xlsx.errorCheckingRules";
/** The saved Error Checking rules, or the session copy, or Excel's defaults. */
export declare function savedErrorRules(): ErrorRule[];
/** Persists the enabled Error Checking rules. */
export declare function saveErrorRules(rules: readonly ErrorRule[]): void;
/** Forgets the saved rules (tests, and a reset). */
export declare function clearSavedErrorRules(): void;
