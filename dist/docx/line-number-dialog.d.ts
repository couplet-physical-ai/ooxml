import { type SectionProperties } from 'ooxml-core/docx';
import type { FormatDialog } from './font-dialog.js';
export type LineNumberSettings = NonNullable<SectionProperties['lineNumberSettings']>;
export interface LineNumberHost {
    section(): SectionProperties | undefined;
    canEdit(): boolean;
    apply(settings: LineNumberSettings | undefined): void;
    restoreFocus(): void;
}
/** Word's Line Numbers options, applied to the section holding the selection. */
export declare function createLineNumberDialog(host: LineNumberHost): FormatDialog;
