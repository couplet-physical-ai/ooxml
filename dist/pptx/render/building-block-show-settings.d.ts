import type { PptxCustomShow, PptxPresentationProperties } from 'ooxml-core/pptx';
import type { BuildingBlockFailureCode, BuildingBlockResult } from './building-block-actions.js';
/**
 * Framework-free model behind Slide Show > Set Up Slide Show, for the bundled dialog and for a
 * host that renders its own (`useViewerBuildingBlocks().actions.setUpSlideShow`). One function
 * applies a change to the settings (with the dialog's rules: a kiosk show loops, a range starts
 * as the whole deck, a custom show defaults to the first), one validates the result and one
 * describes it with every default resolved. The monitor and a laser colour are not modelled by
 * the deck, so they are not offered.
 */
/** The deck facts a settings change depends on. */
export interface SlideShowSettingsContext {
    slideCount: number;
    customShows: readonly Pick<PptxCustomShow, 'id' | 'name'>[];
}
export type SlideShowType = NonNullable<PptxPresentationProperties['showType']>;
export type SlideShowAdvanceMode = NonNullable<PptxPresentationProperties['advanceMode']>;
export type SlideShowSlidesMode = NonNullable<PptxPresentationProperties['showSlidesMode']>;
/** The fields Set Up Show edits. A host passes only what it changes. */
export type SlideShowSettingsPatch = Pick<PptxPresentationProperties, 'showType' | 'loopContinuously' | 'showWithNarration' | 'showWithAnimation' | 'showSubtitles' | 'advanceMode' | 'showSlidesMode' | 'showSlidesFrom' | 'showSlidesTo' | 'showSlidesCustomShowId' | 'penColor' | 'kioskRestartTime' | 'showScrollbar'>;
/** The settings after `patch`, with the dialog's dependent defaults. Inputs are not mutated. */
export declare function applySlideShowSettingsPatch(current: PptxPresentationProperties, patch: Partial<PptxPresentationProperties>, context: SlideShowSettingsContext): PptxPresentationProperties;
/** Whether `settings` may be stored: known enums, a sane range and a custom show that exists. */
export declare function validateSlideShowSettings(settings: PptxPresentationProperties, context: SlideShowSettingsContext): BuildingBlockResult;
/** The current settings with every default resolved, as a host's form needs them. */
export interface SlideShowSettingsView {
    showType: SlideShowType;
    loop: boolean;
    /** Narration is played (the model stores the negation, "show without narration"). */
    playNarration: boolean;
    playAnimation: boolean;
    subtitles: boolean;
    advanceMode: SlideShowAdvanceMode;
    slidesMode: SlideShowSlidesMode;
    rangeFrom: number;
    rangeTo: number;
    customShowId: string | undefined;
    penColor: string | undefined;
    /** Kiosk auto-restart, in milliseconds. */
    kioskRestartTime: number | undefined;
    /** Browsed shows: show the scrollbar (the schema default is true). */
    showScrollbar: boolean;
    slideCount: number;
    customShows: {
        id: string;
        name: string;
    }[];
}
export declare function describeSlideShowSettings(settings: PptxPresentationProperties, context: SlideShowSettingsContext): SlideShowSettingsView;
/**
 * Apply `patch` to `current`: the new settings to store, or the code they are refused with. The
 * caller stores them and marks the deck dirty.
 */
export declare function resolveSlideShowSettings(current: PptxPresentationProperties, patch: SlideShowSettingsPatch, context: SlideShowSettingsContext): {
    ok: true;
    settings: PptxPresentationProperties;
} | {
    ok: false;
    code: BuildingBlockFailureCode;
};
//# sourceMappingURL=building-block-show-settings.d.ts.map