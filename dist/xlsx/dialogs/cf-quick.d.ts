import type { ConditionalRule, DifferentialStyle, TimePeriod } from 'ooxml-core/xlsx';
import type { EditorContext } from 'ooxml-core/xlsx/ui';
export declare const QUICK_KINDS: string[];
/** The rule a quick dialog builds from its fields (exported for tests). */
export declare function quickRule(kind: string, values: string[], style: DifferentialStyle, extra: {
    rank?: number;
    unique?: boolean;
    period?: TimePeriod;
}): ConditionalRule;
export declare function cfQuickDialog(ctx: EditorContext, props: unknown): Promise<ConditionalRule | undefined>;
