import type { VisioRuleResult, VisioValidation } from 'ooxml-core/visio';
import type { Translate } from './issues-text.js';
/** "n rules were not checked", with each rule and why; hidden when every rule was checked. */
export declare function renderUncheckedRules(host: HTMLDetailsElement, validation: VisioValidation | undefined, results: readonly VisioRuleResult[], t: Translate): void;
/** The results of a check that failed as a whole: every rule it would have run is not checked. */
export declare const failedRules: (validation: VisioValidation | undefined, why: string) => VisioRuleResult[];
