/**
 * The names a localized Word shows for its built-in styles. A file stores the English name
 * (`heading 1`, `Quote`) whatever the language of the Word that saved it, and Word's French,
 * German, Spanish and Chinese interfaces list those styles under their own names ("Titre 1",
 * "Überschrift 1"). Only the shown name changes: styles are still applied, saved and matched by
 * their stored name and id.
 */
import { type StyleMetadata } from 'ooxml-core/docx';
import type { EditorLocale } from './localization.js';
/**
 * The localized name of a built-in style (one not marked `w:customStyle`) in `locale`, without
 * its aliases; undefined for any other style, or when `locale` has no name for it.
 */
export declare function builtinStyleLabel(style: Pick<StyleMetadata, 'id' | 'name' | 'customStyle'>, locale: EditorLocale): string | undefined;
/**
 * The name Word shows for `style` in `locale`: the localized name of a built-in style, then its
 * aliases; any other style keeps `styleDisplayName`.
 */
export declare function localizedStyleName(style: Pick<StyleMetadata, 'id' | 'name' | 'aliases' | 'customStyle'>, locale: EditorLocale): string;
