import type { VisioRuleResult } from 'ooxml-core/visio';
/** Runs the rule sets a drawing carries, away from the page. Loaded with the first such check. */
export declare function checkDrawingRules(source: Uint8Array): Promise<VisioRuleResult[]>;
