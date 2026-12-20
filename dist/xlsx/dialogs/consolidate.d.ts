import { type ConsolidateResult } from 'ooxml-core/xlsx';
import type { EditorContext } from 'ooxml-core/xlsx/ui';
export declare function openConsolidate(ctx: EditorContext): Promise<ConsolidateResult | undefined>;
