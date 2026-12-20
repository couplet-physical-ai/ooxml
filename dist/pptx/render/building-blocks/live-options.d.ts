/**
 * Which building-block options apply to a mounted canvas without remounting it, and how a binding
 * whose engine reads an option only once applies a change. React, Vue, Svelte and Angular follow
 * every live option through their own reactivity; the vanilla engine is imperative, so its blocks
 * run {@link applyBuildingBlockLiveOptions} from `update()`.
 *
 * @module render/building-blocks/live-options
 */
import type { CollaborationInput } from '../collaboration-options.js';
import type { GoogleFontsOption } from '../google-webfonts.js';
import { type HostFontsOption } from '../../../fonts/host-fonts.js';
/**
 * The options every binding's building blocks apply to a mounted canvas at once, keeping the
 * open document (its edits, selection and undo history). `limits` and `initialSlide` apply to
 * the next load; the rest of a binding's viewer options are documented per binding.
 */
export declare const BUILDING_BLOCK_LIVE_OPTIONS: readonly ['content', 'canEdit', 'onRequest', 'fileLimits', 'hiddenActions', 'listConversionScope', 'collaboration', 'googleFonts', 'fonts', 'allowExternalContent'];
export type BuildingBlockLiveOption = (typeof BUILDING_BLOCK_LIVE_OPTIONS)[number];
/** The options {@link applyBuildingBlockLiveOptions} compares. */
export interface BuildingBlockLiveOptionValues {
    collaboration?: CollaborationInput | null | undefined;
    googleFonts?: GoogleFontsOption | undefined;
    fonts?: HostFontsOption;
    allowExternalContent?: boolean | undefined;
}
/** What an imperative engine does when a live option changed. */
export interface BuildingBlockLiveOptionPort {
    /** Join the room (any running session is left first). */
    startCollaboration(input: CollaborationInput): unknown;
    stopCollaboration(): void;
    /** Lock Trust Center > "Download fonts" to the host policy and refresh the deck's webfonts. */
    setGoogleFonts(option: GoogleFontsOption | undefined): void;
    /** Register the host's fonts in place of the previous ones (`createPptxHostFonts`). */
    setFonts(fonts: HostFontsOption): void;
    /** Lock Trust Center > "Allow external content" (unset: the user decides). */
    setAllowExternalContent(allow: boolean | undefined): void;
}
/**
 * The collaboration a change of the option asks for: `start` with the new input, `stop`, or
 * nothing. Compared by the resolved config's identity (an options object re-created with the
 * same `collaboration` value does not rejoin), as every binding's viewer compares it.
 */
export declare function collaborationOptionChange(previous: CollaborationInput | null | undefined, next: CollaborationInput | null | undefined): {
    kind: 'start';
    input: CollaborationInput;
} | {
    kind: 'stop';
} | null;
/** True when the host `googleFonts` policy changed what fonts load (the lock or the mirror). */
export declare function googleFontsOptionChanged(previous: GoogleFontsOption | undefined, next: GoogleFontsOption | undefined): boolean;
/** Apply the live options that changed between `previous` and `next` to an imperative engine. */
export declare function applyBuildingBlockLiveOptions(previous: BuildingBlockLiveOptionValues, next: BuildingBlockLiveOptionValues, port: BuildingBlockLiveOptionPort): void;
//# sourceMappingURL=live-options.d.ts.map