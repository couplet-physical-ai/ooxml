export type PasswordValidationError = 'required' | 'mismatch' | 'tooShort' | null;
/** Score a presentation password from 0 (very weak) to 4 (very strong). */
export declare function getPasswordStrength(password: string): number;
/** Validate the password pair used by the protection dialog. */
export declare function validatePasswordPair(password: string, confirmation: string): PasswordValidationError;
//# sourceMappingURL=password-protection.d.ts.map