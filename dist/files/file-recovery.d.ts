import type { DocumentStorage } from 'ooxml-core/embedding';
import type { OfficeOptionValues } from '../dialog/options-dialog.js';
import { DEFAULT_RECOVERY_OPTIONS } from './recovery-options.js';
import { type RecoveryEntry } from './recovery-store.js';
type RecoveryOptions = typeof DEFAULT_RECOVERY_OPTIONS;
type Product = 'docx' | 'xlsx';
interface OpenedFile {
    name: string;
    original: Uint8Array;
    /** A recovery snapshot cannot establish ownership of the original macro project. */
    protectOriginal?: boolean;
    restore(bytes: Uint8Array, source: RecoveryEntry): Promise<void>;
}
interface RecoveryHost {
    element: HTMLElement;
    storage(): DocumentStorage | undefined;
    canRecover(): boolean;
    dirty(): boolean;
    requiresCopy?(): boolean;
    snapshot(): Promise<Uint8Array | undefined>;
    report(message: string, failed?: boolean): void;
    locale(): string;
    t(text: string): string;
}
/** Keeps one recovery copy of an open file, independently of the user's normal saves. */
export declare class FileRecovery {
    #private;
    private readonly host;
    constructor(product: Product, host: RecoveryHost);
    get options(): RecoveryOptions;
    get requiresCopy(): boolean;
    /** The content now open cannot stand in for the original file: keep it, until another opens. */
    protect(): void;
    apply(values: OfficeOptionValues, changed: readonly string[]): void;
    connect(): void;
    disconnect(): void;
    reset(): void;
    opened({ original, ...file }: OpenedFile, restored?: RecoveryEntry): void;
    saved(): void;
    /** Capture the open file before an explicit save that may take time. */
    saveAcknowledgement(): (name?: string) => void;
}
export {};
