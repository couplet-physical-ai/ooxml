/** Per-script span decoration adapter. Font decisions live in core/text. */
import { type ScriptFontSet } from 'ooxml-core/text';
import type { RunStyle } from './text-run-style.js';
export { resolveScriptFontSet, type ScriptFontSet, type ScriptFontFields } from 'ooxml-core/text';
export interface ScriptFontPiece {
    text: string;
    style?: RunStyle;
}
/** Repeat non-inherited text decorations on each span that changes its font. */
export declare function splitRunByScriptFont(text: string, fonts: ScriptFontSet, baseFontFamily: string, nestedDecoration?: RunStyle): ScriptFontPiece[] | undefined;
//# sourceMappingURL=text-script-fonts.d.ts.map