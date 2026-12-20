/** Stable ids for cards in the no-selection property inspector. */
export declare const INSPECTOR_CARD_IDS: readonly ['presentation', 'theme', 'themeOverride', 'slideSize', 'slideTransition', 'notesHandout', 'document', 'tags', 'slide', 'slideBackground', 'templateBackground'];
export type InspectorCardId = (typeof INSPECTOR_CARD_IDS)[number];
/** Preserve each binding's desktop/mobile default when the host omits the option. */
export declare function initialInspectorOpen(option: boolean | undefined, defaultOpen?: boolean): boolean;
//# sourceMappingURL=inspector-customization.d.ts.map