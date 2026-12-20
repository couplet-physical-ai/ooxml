import type { Translator } from '../i18n/translator.js';
import type { RibbonControlId } from '../render/customization/index.js';
import { type RecordTarget } from '../render/ribbon-record-commands.js';
/** Handled by the shared Record tab from every binding. */
export declare function runRecordRibbonAction(host: HTMLElement, id: RibbonControlId, target: () => RecordTarget | undefined, t: Translator): void;
//# sourceMappingURL=ribbon-record-actions.d.ts.map