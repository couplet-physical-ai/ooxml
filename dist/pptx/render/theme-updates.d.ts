/**
 * A theme change applied to the deck state: the slides and the master/layout elements re-resolved
 * against the new colour and font schemes, and the theme and colour map that go with them.
 *
 * Synchronous and handler-free, so a binding can take the result into its state (and its undo
 * history) at once and write the theme parts afterwards (`writeThemeParts`). The Design galleries
 * and the assistant's theme edits both go through it.
 *
 * @module render/theme-updates
 */
import type { PptxTheme, PptxThemeColorScheme, PptxThemeFontScheme } from 'ooxml-core/pptx';
import type { DeckStyleState } from './deck-style.js';
export declare function withColors(state: DeckStyleState, colorScheme: PptxThemeColorScheme): DeckStyleState;
export declare function withFonts(state: DeckStyleState, fontScheme: PptxThemeFontScheme): DeckStyleState;
export declare function withName(state: DeckStyleState, name: string | undefined): DeckStyleState;
/** The state partial theme `updates` (colour scheme, font scheme, name) produce from `base`. */
export declare function withThemeUpdates(base: DeckStyleState, updates: Partial<Pick<PptxTheme, 'colorScheme' | 'fontScheme' | 'name'>>): DeckStyleState;
//# sourceMappingURL=theme-updates.d.ts.map