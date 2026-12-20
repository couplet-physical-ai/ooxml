import { type VisioRuleResult } from 'ooxml-core/visio';
export type RulesWorkerResponse = {
    type: 'results';
    results: VisioRuleResult[];
} | {
    type: 'error';
    message: string;
};
