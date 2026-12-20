import { type PptxHandler, type PptxSlide } from 'ooxml-core/pptx';
import type { VbaOfficeHost } from 'ooxml-core/vba/run';
import type { ElementUpdate } from './element-update-batch.js';
type PowerPointVbaOptions = {
    readonly name: () => string | undefined;
    readonly locale: () => string;
    readonly readOnly: () => boolean;
    readonly slides: () => readonly PptxSlide[];
    readonly updateElements?: (updates: readonly ElementUpdate[], mayCommit: () => boolean) => Promise<void>;
    readonly editingText?: () => boolean;
    readonly onChange: () => void;
};
export declare function presentationOfficeHost(options: Pick<PowerPointVbaOptions, 'name' | 'slides'> & Partial<Pick<PowerPointVbaOptions, 'readOnly' | 'updateElements' | 'editingText'>>, signal?: AbortSignal, basic?: boolean): Promise<VbaOfficeHost>;
/** A binding supplies its root and loaded handler; the document session owns consent and edits. */
export declare function mountPowerPointVba(host: HTMLElement, options: PowerPointVbaOptions): {
    document(_handler: PptxHandler | null | undefined): void;
    dispose(): void;
};
export {};
//# sourceMappingURL=vba-session.d.ts.map