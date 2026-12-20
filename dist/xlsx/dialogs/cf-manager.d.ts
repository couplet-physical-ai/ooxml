import { type ConditionalFormat } from 'ooxml-core/xlsx';
import type { EditorContext } from 'ooxml-core/xlsx/ui';
import { type RuleEdit } from './cf-rule.js';
/** Flattens a sheet's formats into one entry per rule, sorted by priority. */
export declare function stageRules(formats: ConditionalFormat[]): RuleEdit[];
/** One conditional format per staged rule, priorities 1..n in list order. */
export declare function unstageRules(entries: RuleEdit[]): ConditionalFormat[];
export declare function cfManagerDialog(ctx: EditorContext): Promise<ConditionalFormat[] | undefined>;
