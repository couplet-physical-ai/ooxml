/** The first family of a `font` shorthand (`italic 700 40px "A B", C`), unquoted. */
export declare function firstFontFamily(font: string): string | undefined;
/** Whether `font`'s first family paints with its own face, as described in the module comment. */
export declare function isFontSettled(font: string): boolean;
/**
 * `settled`: the font paints with its own face; `loading`: a web font face of
 * the family exists but has not loaded (its own box is about to be known);
 * `missing`: no face and not installed, so the browser paints a fallback (a
 * face may still arrive).
 */
export declare function fontState(font: string): 'settled' | 'loading' | 'missing';
/** Forget which families are installed, for a face that has since been added. */
export declare function resetInstalledFontCache(): void;
//# sourceMappingURL=font-settled.d.ts.map