/**
 * Framework-neutral viewer preferences surfaced by Settings dialogs.
 *
 * Every field is a boolean toggle on purpose: the bindings iterate
 * `keyof ViewerPreferences` and hand each value to a `(key, boolean)` setter,
 * so the deck-authored view properties (grid spacing is a number) live on the
 * extending {@link DeckViewPreferences} instead.
 */
export interface ViewerPreferences {
    autoSave: boolean;
    spellCheck: boolean;
    showGrid: boolean;
    showRulers: boolean;
    snapToGrid: boolean;
    reducedMotion: boolean;
}
export type ViewerSettings = ViewerPreferences;
/**
 * Viewer preferences plus the `ppt/viewProps.xml` fields the round-trip in
 * {@link viewerPreferencesFromViewProperties} seeds from the deck itself. All
 * optional, so a plain {@link ViewerPreferences} is assignable.
 */
export interface DeckViewPreferences extends ViewerPreferences {
    /** `p:viewPr/p:slideViewPr/p:cSldViewPr/@snapToObjects`. */
    snapToObjects?: boolean;
    /** `p:viewPr/p:slideViewPr/p:cSldViewPr/@showGuides`. */
    showGuides?: boolean;
    /** `p:viewPr/p:gridSpacing/@cx`, in positive DrawingML (EMU) units. */
    gridSpacingCx?: number;
    /** `p:viewPr/p:gridSpacing/@cy`, in positive DrawingML (EMU) units. */
    gridSpacingCy?: number;
}
export declare const DEFAULT_VIEWER_PREFERENCES: ViewerPreferences;
export declare const DEFAULT_VIEWER_SETTINGS: ViewerPreferences;
/** The heading a shortcut is listed under in the keyboard shortcut help. */
export type ShortcutReferenceGroup = 'history' | 'clipboard' | 'editing' | 'navigation' | 'general';
export interface ShortcutReferenceItem {
    actionKey: string;
    shortcut: string;
    group: ShortcutReferenceGroup;
}
export declare const VIEWER_SHORTCUT_REFERENCE: readonly ShortcutReferenceItem[];
/** One heading of the shortcut help and the shortcuts under it. */
export interface ShortcutReferenceBucket {
    group: ShortcutReferenceGroup;
    labelKey: string;
    shortcuts: ShortcutReferenceItem[];
}
/** `items` under their headings, in heading order; a heading with no shortcut is left out. */
export declare function groupShortcutReference(items?: readonly ShortcutReferenceItem[]): ShortcutReferenceBucket[];
export declare const SHORTCUT_REFERENCE_ITEMS: readonly ShortcutReferenceItem[];
export interface ViewerPreferenceToggle {
    key: keyof ViewerPreferences;
    labelKey: string;
}
export type SettingToggleSpec = ViewerPreferenceToggle;
export declare const VIEWER_PREFERENCE_TOGGLES: readonly ViewerPreferenceToggle[];
export declare const SETTING_TOGGLES: readonly ViewerPreferenceToggle[];
export declare function updateViewerPreference<K extends keyof ViewerPreferences>(preferences: ViewerPreferences, key: K, value: ViewerPreferences[K]): ViewerPreferences;
/**
 * The subset of `PptxData` this round-trip reads: `ppt/viewProps.xml`'s
 * `slideViewPr` (snap-to-grid, snap-to-objects, show-guides) and grid spacing.
 * Declared structurally, matching `ooxml-core/pptx`'s `PptxData` shape,
 * rather than importing it, so a binding can pass a lighter view model.
 */
export interface ViewPropertiesSource {
    readonly viewProperties?: {
        readonly slideViewPr?: {
            readonly snapToGrid?: boolean;
            readonly snapToObjects?: boolean;
            readonly showGuides?: boolean;
        };
        readonly gridSpacing?: {
            readonly cx?: number;
            readonly cy?: number;
        };
    };
}
/**
 * Seed viewer preferences from a loaded deck's `ppt/viewProps.xml`, falling
 * back to `defaults` for anything the file didn't carry.
 *
 * `ViewerPreferences` previously always started from hard-coded defaults even
 * when the source `.pptx` explicitly authored `snapToGrid="0"` or shipped its
 * own grid spacing, so a deck's own view settings were silently discarded on
 * load. Every field is read independently (a deck can set `snapToGrid`
 * without `showGuides`, etc.), so only the fields actually present override
 * the default.
 */
export declare function viewerPreferencesFromViewProperties(data: ViewPropertiesSource, defaults: DeckViewPreferences): DeckViewPreferences;
/**
 * The partial `viewProperties` shape core's `applyViewPropertiesPart` writes
 * back to `ppt/viewProps.xml` for a set of viewer preferences.
 *
 * Deliberately partial and additive: `applyViewPropertiesPart` merges onto
 * `props.rawXml` when present (see `buildViewPropertiesXml` in
 * `pptx-view-props-helpers.ts`), so this only needs to carry the fields this
 * module owns, never a full `PptxViewProperties`.
 */
export declare function viewPropertiesPatchFromPreferences(preferences: DeckViewPreferences): {
    slideViewPr: {
        snapToGrid: boolean;
        snapToObjects: boolean;
        showGuides: boolean;
    };
    gridSpacing?: {
        cx: number;
        cy: number;
    };
};
//# sourceMappingURL=viewer-preferences.d.ts.map