import { type RemoveSubtotalsResult, type SubtotalFunction, type SubtotalResult } from 'ooxml-core/xlsx';
import type { EditorContext } from 'ooxml-core/xlsx/ui';
/** Shared aggregation function choices for Subtotal and Consolidate dialogs. */
export declare const SUBTOTAL_FUNCTION_OPTIONS: ReadonlyArray<readonly [SubtotalFunction, string]>;
export declare function openSubtotal(ctx: EditorContext): Promise<SubtotalResult | RemoveSubtotalsResult | undefined>;
