import type { VisioDocument } from 'ooxml-core/visio';
import { type ViewerController } from './controller.js';
import type { Translate } from './issues-text.js';
/** `stale`: another drawing is open, or the results were dropped. An error: nothing was checked. */
export type OwnRulesOutcome = 'checked' | 'changed' | 'stale' | Error;
type Rule = {
    ruleSetId: string;
    ruleId: string;
};
/** The last check of the rule sets the drawing itself carries, and where its issues are kept. */
export declare class OwnRules {
    #private;
    private readonly controller;
    constructor(controller: ViewerController);
    get running(): boolean;
    /** True while the issues shown are not in the file. */
    get listedOnly(): boolean;
    /** How many rules the last check could not check. */
    get unchecked(): number;
    has(document: VisioDocument): boolean;
    /** Whether the last check ran a rule, or left it alone because it is ignored. */
    ran(rule: Rule | undefined): boolean;
    reset(): void;
    /** The drawing whose issues the window lists. */
    listed(document: VisioDocument): VisioDocument;
    check(): Promise<OwnRulesOutcome>;
    renderUnchecked(host: HTMLDetailsElement, t: Translate): void;
}
export {};
