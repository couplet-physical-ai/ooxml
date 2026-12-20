/**
 * English names for the two animation preset vocabularies, split out of
 * `translations-en` because 278 mechanical name entries would drown the
 * hand-written UI copy in that file.
 *
 * Two groups live here:
 *
 *  - the `PptxAnimationPreset` tokens the main dictionary never named, which
 *    a loaded deck can put in a timeline row the moment its OOXML preset maps
 *    onto one of them;
 *  - every entry in `ooxml-core/pptx`'s OOXML preset catalogue, keyed by the
 *    slug `animationCatalogPresetLabelKey` derives from the preset id.
 *
 * WHY the catalogue is duplicated here rather than read from its `label`
 * field: the catalogue's labels are English constants baked into a data table
 * that the parser and writer also use, so a locale has nowhere to override
 * them. Naming every preset through the dictionary instead is what makes the
 * German/Spanish/French coverage tests able to prove no preset falls back to
 * an untranslated string.
 *
 * @module i18n/translations-en-animation-presets
 */
export declare const animationPresetTranslationsEn: Record<string, string>;
//# sourceMappingURL=translations-en-animation-presets.d.ts.map