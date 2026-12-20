/**
 * Bullet markers and text in symbol fonts on devices that lack the font.
 *
 * PowerPoint's square, star, arrow and check bullets are Wingdings characters
 * (`§`, `v`, `Ø`, `ü`). Where Wingdings is installed the browser paints the
 * glyph; on iPadOS, Android or Linux the character falls back to an ordinary
 * font and the bullet shows as a literal `§` (issue #290). When the browser
 * cannot paint the glyph in its font, the marker is replaced by its Unicode
 * equivalent and painted in the paragraph's typeface instead. Runs in a
 * symbol font (a Wingdings checkmark column, Symbol Greek, an `a:sym` glyph)
 * get the same treatment.
 */
import type { SymbolGlyphProbe } from 'ooxml-core/text';
import type { ParagraphBulletResult } from './bullet-list.js';
import type { ParagraphRun } from './paragraph-types.js';
/** Reports whether `family` really paints `char`, rather than a fallback font. */
export type { SymbolGlyphProbe };
/**
 * Canvas probe: a glyph the font lacks is drawn by the fallback, so its advance
 * matches the fallback's own in two unrelated generic families. Without a
 * canvas (server rendering, tests) the font counts as missing, as it is on most
 * devices.
 */
export declare const canvasSymbolGlyphProbe: SymbolGlyphProbe;
/** Forget the probe answers: the faces of the page changed (host fonts added or removed). */
export declare function resetSymbolGlyphProbeCache(): void;
/**
 * The bullet as this device can show it: unchanged unless its font is a symbol
 * font the browser cannot paint the marker in, in which case the marker is its
 * Unicode equivalent (a plain bullet when none is known), drawn in the paragraph
 * typeface with the bundled symbol font as its last resort.
 */
export declare function displayableSymbolBullet(bullet: ParagraphBulletResult | undefined, probe?: SymbolGlyphProbe, paragraphFamily?: string): ParagraphBulletResult | undefined;
/**
 * The paragraph's runs as this device can show them: text in a symbol font the
 * browser cannot paint is rewritten in Unicode and drawn in `fallbackFamily`.
 * `bodyFamily` is the text body's own family, which runs that name no font of
 * their own inherit (a text box set wholly in Wingdings). Runs in ordinary
 * fonts are returned as they are.
 */
export declare function displayableSymbolRuns(runs: ParagraphRun[], fallbackFamily: string, probe?: SymbolGlyphProbe, bodyFamily?: string): ParagraphRun[];
//# sourceMappingURL=symbol-font-fallback.d.ts.map