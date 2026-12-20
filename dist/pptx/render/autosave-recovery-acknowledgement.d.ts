import type { DocumentStorage } from 'ooxml-core/embedding';
/** The exact snapshot this tab has already loaded for `filePath`, if any. */
export declare function getAcknowledgedAutosaveRecoveryTimestamp(filePath: string, storage?: DocumentStorage | null): number | undefined;
/** Remember that this tab has loaded this exact snapshot without deleting it. */
export declare function acknowledgeAutosaveRecovery(record: {
    key: string;
    timestamp: number;
}, storage?: DocumentStorage | null): void;
/** Undo an acknowledgement when loading that exact snapshot failed. */
export declare function clearAutosaveRecoveryAcknowledgement(record: {
    key: string;
    timestamp: number;
}, storage?: DocumentStorage | null): void;
//# sourceMappingURL=autosave-recovery-acknowledgement.d.ts.map