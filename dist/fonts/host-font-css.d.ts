import { type HostFont } from './host-font-keys.js';
/** One entry's `@font-face` rule, or `''` for a `FontFace` or an entry CSS cannot carry safely. */
export declare function hostFontFaceRule(font: HostFont): string;
/** The rules of every entry CSS can carry, in order, once each. */
export declare function hostFontFaceRules(fonts: readonly HostFont[] | null | undefined): string[];
/** {@link hostFontFaceRules} as one stylesheet text, or `''`. */
export declare function hostFontFaceCss(fonts: readonly HostFont[] | null | undefined): string;
