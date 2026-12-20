import type { PptxCustomShow, PptxSlide } from 'ooxml-core/pptx';
import type { BuildingBlockFailureCode } from './building-block-actions.js';
/**
 * Framework-free edits behind Slide Show > Custom Slide Show > Custom Shows for a host that
 * renders its own list (`useViewerBuildingBlocks().actions.customShows`). Each edit runs on the
 * same headless controller the bundled dialog uses, so naming (a clash gets a numeric suffix),
 * ids and the clean-up of jumps into a removed show are identical; the host applies it at once
 * instead of through an OK button.
 */
/** One edit of the deck's custom shows. */
export type CustomShowEdit = {
    kind: 'create';
    name: string;
    slideRIds?: readonly string[];
} | {
    kind: 'rename';
    id: string;
    name: string;
} | {
    kind: 'setSlides';
    id: string;
    slideRIds: readonly string[];
} | {
    kind: 'copy';
    id: string;
    name?: string;
} | {
    kind: 'remove';
    id: string;
};
/** What storing an edit needs, mirroring the Custom Shows dialog's OK. */
export interface CustomShowEditOutcome {
    shows: PptxCustomShow[];
    /** The slides with jumps into a removed show cleared, undefined when none changed. */
    slides: PptxSlide[] | undefined;
    /** The show the edit created or changed (undefined for a removal). */
    showId: string | undefined;
}
export type CustomShowEditResult = ({
    ok: true;
} & CustomShowEditOutcome) | {
    ok: false;
    code: BuildingBlockFailureCode;
};
/** Apply `edit` to `shows`; refused with a code when it names an unknown show or slide. */
export declare function applyCustomShowEdit(shows: readonly PptxCustomShow[], slides: readonly PptxSlide[], edit: CustomShowEdit): CustomShowEditResult;
/** The slides, in show order, that custom show `id` would play; refused when it is unknown or empty. */
export declare function resolveCustomShowStart(shows: readonly PptxCustomShow[], slides: readonly PptxSlide[], id: string): {
    ok: true;
    firstSlideIndex: number;
} | {
    ok: false;
    code: BuildingBlockFailureCode;
};
/** A custom show as a host's list needs it. */
export interface CustomShowSummary {
    id: string;
    name: string;
    /** The slide list as relationship ids, in show order (a slide may repeat). */
    slideRIds: string[];
    /** How many of those still resolve to a slide of the deck. */
    slideCount: number;
}
/** A slide a custom show may list. */
export interface CustomShowSlideChoice {
    rId: string;
    /** 1-based number in the deck. */
    number: number;
}
export declare function describeCustomShows(shows: readonly PptxCustomShow[], slides: readonly PptxSlide[]): {
    shows: CustomShowSummary[];
    slides: CustomShowSlideChoice[];
};
//# sourceMappingURL=building-block-custom-shows.d.ts.map