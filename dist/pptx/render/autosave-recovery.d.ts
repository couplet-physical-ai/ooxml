/**
 * @fileoverview "Is there a recoverable snapshot for this deck, and what should
 * the prompt say?"
 *
 * Every binding writes crash-recovery snapshots into the shared IndexedDB store
 * (`./autosave-store`). Until now only React ever looked for one again, and
 * even it merely popped the Version History panel open, which never says the
 * word "recover". In the other four the data was there and nothing surfaced it,
 * so the feature was invisible: the user closed a crashed tab, reopened the
 * deck, and silently got the pre-crash version back.
 *
 * The decision lives here as one pure function so all five ask the same
 * questions in the same order, and each binding does nothing but render the
 * descriptor as its own dialog.
 *
 * @module render/autosave-recovery
 */
import type { DocumentStorage } from 'ooxml-core/embedding';
import type { AutosaveRecord } from './autosave-store.js';
/** Snapshots older than this are not offered: the session they belong to is gone. */
export declare const AUTOSAVE_RECOVERY_WINDOW_MS: number;
export interface AutosaveRecoveryProbeInput {
    /** This load has already been probed (the check is once per loaded deck). */
    readonly alreadyChecked: boolean;
    /** The IndexedDB key. Nothing to look up without one. */
    readonly filePath: string | undefined;
    /** True while the load pipeline is running. */
    readonly loading: boolean;
    /** A load error; a deck that failed to open cannot be compared to a snapshot. */
    readonly error: string | null | undefined;
    /** Slides currently rendered. Zero means nothing opened. */
    readonly slideCount: number;
    /**
     * Whether recovery autosave is permitted at all (see
     * `resolveAutosaveActivation`). A host that switched autosave off is not
     * offered snapshots a previous configuration left behind.
     */
    readonly autosaveAllowed: boolean;
}
/** True when it is worth going to IndexedDB for a snapshot. */
export declare function shouldProbeAutosaveRecovery(input: AutosaveRecoveryProbeInput): boolean;
/** Everything a binding needs to render the recovery dialog, and nothing else. */
export interface AutosaveRecoveryPrompt {
    /** IndexedDB key the snapshot is stored under (the deck's file path/name). */
    readonly filePath: string;
    /** When the snapshot was written (epoch ms). */
    readonly timestamp: number;
    /** Snapshot size in bytes. */
    readonly size: number;
    /** Whole minutes since it was written, floored at 0. */
    readonly ageMinutes: number;
    readonly titleKey: string;
    readonly messageKey: string;
    /** `size` is pre-formatted here because byte units are not translated. */
    readonly messageParams: {
        readonly file: string;
        readonly size: string;
    };
    /** Relative age, reusing the existing autosave age keys. */
    readonly ageKey: string;
    readonly ageParams: {
        readonly count: number;
    };
    readonly restoreKey: string;
    readonly discardKey: string;
}
export interface AutosaveRecoveryPromptInput {
    /** The stored snapshot, or undefined when there is none. */
    readonly record: {
        key: string;
        timestamp: number;
        size: number;
    } | undefined;
    /** Public document name for UI copy; the record key remains storage-only. */
    readonly displayName?: string;
    /** Now, epoch ms. */
    readonly now: number;
    /** Exact snapshot this tab has already loaded for this document. */
    readonly acknowledgedTimestamp?: number;
}
/** Format a snapshot size without translating it: "812 KB", "1.2 MB". */
export declare function formatSnapshotSize(bytes: number): string;
/**
 * The prompt to show, or null when there is nothing worth offering.
 *
 * Rejects, in order: no record, an empty record, and one older than the
 * recovery window. A valid record remains recoverable until explicit discard.
 */
export declare function autosaveRecoveryPrompt(input: AutosaveRecoveryPromptInput): AutosaveRecoveryPrompt | null;
export interface AutosaveRecoveryVisibilityInput {
    /** The descriptor the probe produced, if any. */
    readonly prompt: AutosaveRecoveryPrompt | null | undefined;
    /** Whether a slide show is running. */
    readonly presenting: boolean;
}
/**
 * Whether the recovery prompt may be mounted right now.
 *
 * A running slide show has no editor chrome: every editor region must leave the
 * layout, the focus order AND the accessibility tree, and an overlay that merely
 * looks absent does not qualify. This prompt is editor chrome by that
 * definition, and it is also modal, so leaving it mounted puts a full-area
 * backdrop over the show that swallows action-button clicks. That was measured,
 * not theorised: `<div data-pptx-autosave-recovery> intercepts pointer events`
 * is what the click log said.
 *
 * The offer is DEFERRED, not dropped. The probe result is kept, so the prompt
 * appears the moment the show ends. Interrupting someone's presentation with a
 * modal about crash recovery is a worse outcome than answering it a few minutes
 * later, and the snapshot is not going anywhere.
 *
 * Note the deliberate non-fix: making the overlay pointer-transparent instead.
 * A modal that does not take the pointer is a lie (its own buttons stop being
 * clickable), and it would still sit in the accessibility tree during the show.
 */
export declare function shouldShowAutosaveRecoveryPrompt(input: AutosaveRecoveryVisibilityInput): boolean;
export interface AutosaveRecoveryOffer {
    readonly prompt: AutosaveRecoveryPrompt;
    readonly record: AutosaveRecord;
}
/** Format a byte count as a human-readable size (B / KB / MB). */
export declare function formatRecoverySize(bytes: number): string;
/** Version History includes older snapshots outside the automatic offer window. */
export declare function getRecoveryVersions(filePath: string, storage?: DocumentStorage): Promise<AutosaveRecord[]>;
export declare function restoreAutosaveVersion(record: AutosaveRecord, storage: DocumentStorage | undefined, load: (bytes: Uint8Array) => void | Promise<void>): Promise<void>;
/**
 * Look up the snapshot for `filePath` and decide whether to offer it.
 *
 * Never throws: a blocked or missing IndexedDB (or a failing host recovery
 * store, when `storage` provides one) is "nothing to recover".
 */
export declare function probeAutosaveRecovery(filePath: string, now?: number, displayName?: string, storage?: DocumentStorage | null): Promise<AutosaveRecoveryOffer | null>;
/** A recovery snapshot cannot establish that the original project and signatures survived. */
export declare function isRecoveredPresentation(input: unknown): boolean;
/**
 * The user accepted: hand back the bytes for the binding to load. The snapshot
 * remains recoverable until the user explicitly discards it.
 */
export declare function acceptAutosaveRecovery<T extends Pick<AutosaveRecord, 'data'>>(record: T): Uint8Array;
/**
 * The user declined: drop the snapshot. Deliberately destructive, because
 * "Discard" that leaves the file behind would ask again in the next tab, and
 * the editor's own autosave writes a fresh one the moment they edit anything.
 */
export declare function discardAutosaveRecovery(record: {
    key: string;
    timestamp: number;
}, storage?: DocumentStorage | null): Promise<void>;
/** The displayed version is gone. Get a new decision for its replacement. */
export declare class AutosaveRecoveryChanged extends Error {
    constructor();
}
//# sourceMappingURL=autosave-recovery.d.ts.map