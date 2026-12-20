/**
 * `capabilities.copy` off: nothing leaves the workbook. The grid's own clipboard refuses
 * (`clipboard.ts`); this gate covers every other field of the editor that shows cell content and
 * copies natively (the formula bar, dialogs, panes), and drags of selected text out of them.
 */
import type { EditorContext } from 'ooxml-core/xlsx/ui';
export declare function attachCopyGate(host: HTMLElement, ctx: EditorContext): void;
