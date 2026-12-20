import type { MediaFileType } from './media-file-type.js';
/**
 * Framework-free decisions behind the host-owned workflows of a custom shell built on the
 * building-block API (`useViewerBuildingBlocks`): which actions can run right now and why not,
 * and whether a file a host's own picker returned may be inserted. The binding only maps these
 * onto its state and operations. Messages are deliberately codes, not English text: the host
 * renders the feedback in its own language.
 */
/** Why a host-driven operation did not run. */
export type BuildingBlockFailureCode = 
/** The deck is still loading, failed to load, or has no active slide. */
'not-ready'
/** The viewer is not editable (view-only, a mode other than edit, or no edit permission). */
 | 'read-only'
/** The deck is read-only recommended / in Protected View, so inserting is blocked. */
 | 'protected' | 'no-slide' | 'no-selection' | 'no-file' | 'empty-file' | 'unsupported-type' | 'file-too-large'
/** The file could not be decoded (a corrupt or unreadable image). */
 | 'decode-failed'
/** The slide, deck or selection changed while the operation was in flight. */
 | 'stale-target'
/** A link target that is unsafe (script, data or similar scheme). */
 | 'unsafe-url'
/** A link target with nothing to link to. */
 | 'invalid-target' | 'no-hyperlink' | 'no-equation'
/** Find / Replace has no (current) match to act on. */
 | 'no-match'
/** The layout is not one of the active slide's master's layouts. */
 | 'unknown-layout'
/** Chart data with no categories or series, or a series that does not match them. */
 | 'invalid-data' | 'no-layout'
/** An open password that is empty, shorter than four characters. */
 | 'password-required' | 'password-too-short' | 'password-mismatch'
/** The package carries no signature to remove. */
 | 'no-signatures'
/** A slide range that is empty or outside the deck. */
 | 'invalid-range'
/** A custom show that does not exist. */
 | 'unknown-show' | 'unknown-slide' | 'invalid-name'
/** Not possible here: the deck cannot carry it, or it needs a service the building blocks do not run. */
 | 'unsupported';
export type BuildingBlockResult = {
    ok: true;
} | {
    ok: false;
    code: BuildingBlockFailureCode;
};
export declare const BUILDING_BLOCK_OK: BuildingBlockResult;
export declare function buildingBlockFailure(code: BuildingBlockFailureCode): BuildingBlockResult;
/** Default ceilings for a host-picked file (it is inlined as a data URL). */
export declare const HOST_IMAGE_MAX_BYTES: number;
export declare const HOST_MEDIA_MAX_BYTES: number;
export interface HostFileLimits {
    /** Largest accepted image, in bytes. Defaults to {@link HOST_IMAGE_MAX_BYTES}. */
    imageBytes?: number;
    /** Largest accepted audio or video file, in bytes. Defaults to {@link HOST_MEDIA_MAX_BYTES}. */
    mediaBytes?: number;
}
interface FileFacts {
    type: string;
    size: number;
}
/** Whether a host-picked image may be inserted (type, emptiness, size). */
export declare function validateHostImageFile(file: FileFacts | null | undefined, maxBytes?: number): BuildingBlockResult;
/** Whether a host-picked audio or video file may be inserted, and which kind it is. */
export declare function validateHostMediaFile(file: FileFacts | null | undefined, maxBytes?: number): BuildingBlockResult & {
    mediaType?: MediaFileType;
};
export type BuildingBlockActionId = 'insertImage' | 'insertMedia' | 'hyperlink' | 'removeHyperlink' | 'insertSmartArt' | 'insertChart' | 'insertEquation' | 'editEquation' | 'replace' | 'applyLayout' | 'resetLayout' | 'passwordProtection' | 'documentProperties' | 'fontEmbedding' | 'digitalSignatures';
export interface BuildingBlockActionState {
    /** The operation would run now; when false, `reason` says why. */
    available: boolean;
    reason?: BuildingBlockFailureCode;
    /**
     * The toolbar control for this action only raises a request: the host must render the picker or
     * dialog (the building blocks mount none) and call the matching operation. False for actions
     * that run straight from the toolbar or an operation call.
     */
    needsHostUi: boolean;
}
export interface BuildingBlockAvailabilityInput {
    /** The deck is loaded without error. */
    ready: boolean;
    hasActiveSlide: boolean;
    canEdit: boolean;
    /** The viewer mode is `edit`. */
    editing: boolean;
    /** False while read-only recommended or in Protected View. */
    canInsert: boolean;
    hasSelection: boolean;
    selectionHasHyperlink: boolean;
    selectionHasEquation: boolean;
    /** The layouts the active slide may switch to (its master's). */
    layoutCount: number;
    /** The active slide records a layout, so Reset has one to return to. */
    hasCurrentLayout: boolean;
    /** The deck handler that applies a layout is available. */
    hasHandler: boolean;
}
/**
 * Toolbar controls whose dialog or pane the building blocks never mount: they set internal state
 * and nothing appears. A custom shell hides them (`hiddenActions`) or supplies its own UI.
 */
export declare const BUILDING_BLOCK_UNMOUNTED_DIALOG_ACTIONS: readonly ['onOpenBroadcastDialog'];
export declare function describeBuildingBlockActions(input: BuildingBlockAvailabilityInput): Record<BuildingBlockActionId, BuildingBlockActionState>;
export {};
//# sourceMappingURL=building-block-actions.d.ts.map