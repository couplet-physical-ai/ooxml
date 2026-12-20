import type { CellRange, ConditionalRule } from 'ooxml-core/xlsx';
import type { EditorContext } from 'ooxml-core/xlsx/ui';
export interface RuleEdit {
    rule: ConditionalRule;
    ranges: CellRange[];
}
type Kind = 'values' | 'contains' | 'top' | 'average' | 'unique' | 'formula';
export declare function kindOf(rule: ConditionalRule): Kind;
/** Shows the rule editor; resolves the edited rule (priority 1, the caller renumbers). */
export declare function editRuleDialog(ctx: EditorContext, initial?: RuleEdit): Promise<RuleEdit | undefined>;
/** The 'cf-rule' dialog: a new rule on the selection, or `{ format, rule }` edits that rule. */
export declare function cfRuleDialog(ctx: EditorContext, props: unknown): Promise<RuleEdit | undefined>;
export {};
