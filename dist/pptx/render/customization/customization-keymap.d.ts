import type { EditorKeyActionName, EditorKeyGuard, EditorKeyInput, EditorKeyResult } from '../editor-keymap.js';
import type { KeyboardCustomization, ShortcutChord } from './customization-types.js';
/** A parsed `Mod+Shift+D` chord. */
export interface ParsedShortcutChord {
    key: string;
    mod: boolean;
    ctrl: boolean;
    meta: boolean;
    alt: boolean;
    shift: boolean;
}
/** The normalised keyboard slice of a resolved customisation. */
export interface ResolvedKeyboardCustomization {
    disableAll: boolean;
    disabled: ReadonlySet<EditorKeyActionName>;
    remap: ReadonlyMap<EditorKeyActionName, readonly ParsedShortcutChord[]>;
}
/**
 * Parse `Mod+Shift+D` (case-insensitive modifiers, `+` separated; the last
 * segment is the `KeyboardEvent.key`). Returns `null` for an empty chord.
 * A literal plus key is written `Mod+Plus`.
 */
export declare function parseShortcutChord(chord: ShortcutChord): ParsedShortcutChord | null;
/** True when a key press is `chord`. Letter keys compare case-insensitively. */
export declare function matchesShortcutChord(input: EditorKeyInput, chord: ParsedShortcutChord): boolean;
/** Normalise the keyboard slice of a customisation. */
export declare function resolveKeyboardCustomization(keyboard: KeyboardCustomization | undefined): ResolvedKeyboardCustomization;
/**
 * `mapEditorKey` with the host's keyboard customisation applied: disabled
 * commands never fire, remapped commands answer to their new chord(s) instead
 * of the built-in one, and `disableAll` silences the editor keymap entirely.
 * The built-in mode and typing gates still apply to remapped chords.
 */
export declare function mapCustomizedEditorKey(input: EditorKeyInput, guard?: Partial<EditorKeyGuard>, keyboard?: ResolvedKeyboardCustomization): EditorKeyResult;
//# sourceMappingURL=customization-keymap.d.ts.map