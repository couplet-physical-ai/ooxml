import type { CellAddress } from 'ooxml-core/xlsx';
import type { EditorContext } from 'ooxml-core/xlsx/ui';
import type { RulePanel } from './cf-rule-panels.js';
/** The value scales; a formula threshold's relative references are measured from `base`. */
export declare function valuesPanel(ctx: EditorContext, base?: CellAddress): RulePanel;
