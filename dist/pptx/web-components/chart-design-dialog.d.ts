import type { PptxChartData } from 'ooxml-core/pptx';
import type { ContextualControls, ContextualFields } from './contextual-ribbon-fields.js';
/** The picker and sheet edit a local draft. Only OK writes to the original slide. */
export declare function openChartDesignDialog(context: ContextualControls, signal: AbortSignal, action: 'selectData' | 'editData' | 'changeChartType', label: string, { text }: ContextualFields, data: PptxChartData, commit: (next: PptxChartData) => void): void;
//# sourceMappingURL=chart-design-dialog.d.ts.map