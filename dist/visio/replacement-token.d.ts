import { type VisioTextOccurrence, type VisioTextReplacePlan, type VisioTextReplaceScope } from 'ooxml-core/visio/ui';
import type { VisioDocument, VisioEdit } from 'ooxml-core/visio';
declare const replacementToken: unique symbol;
/** Internal owned scope; contains no retained source bytes or document model. */
export interface ViewerTextReplaceToken {
    readonly [replacementToken]: true;
}
export type ViewerTextReplaceScope = VisioTextReplaceScope['scope'];
export interface ReplacementContext {
    readonly sourceGeneration: number;
    readonly documentGeneration: number;
    readonly operationGeneration: number;
    readonly selectionIntent: number;
    readonly navigationIntent: number;
    readonly pageId: string;
    readonly pageIndex: number;
}
interface Scope {
    readonly scope: ViewerTextReplaceScope;
    readonly pageId: string;
    readonly selection: readonly {
        readonly id: string;
        readonly pageId?: string;
    }[];
}
export interface ViewerTextReplacementInput {
    readonly query: string;
    readonly replacement: string;
    readonly mode: 'current' | 'all';
    readonly current?: VisioTextOccurrence;
}
interface Bridge {
    context(): ReplacementContext | undefined;
    document(): VisioDocument | null;
    selection(): Scope['selection'];
    navigate(occurrence: VisioTextOccurrence, context: ReplacementContext): ReplacementContext;
    mutate(edits: readonly VisioEdit[], next: VisioTextOccurrence | undefined, context: ReplacementContext, owner: object): Promise<ReplacementContext>;
    cancel(owner: object): void;
}
export declare const replacementCancelled: () => DOMException;
export declare function sameReplacementContext(a: ReplacementContext, b: ReplacementContext): boolean;
/** Controller orchestration only: core owns scopes, occurrence matching and command planning. */
export declare class ViewerTextReplacement {
    #private;
    private readonly bridge;
    constructor(bridge: Bridge);
    capture(scope: ViewerTextReplaceScope): ViewerTextReplaceToken;
    current(token: ViewerTextReplaceToken): boolean;
    /** Cancellation is bound to this token's application, even after scope intent changes. */
    cancel(token: ViewerTextReplaceToken): void;
    occurrences(token: ViewerTextReplaceToken, query: string): readonly VisioTextOccurrence[];
    plan(token: ViewerTextReplaceToken, input: ViewerTextReplacementInput): VisioTextReplacePlan;
    navigate(token: ViewerTextReplaceToken, occurrence: VisioTextOccurrence, query: string): ViewerTextReplaceToken;
    apply(plan: VisioTextReplacePlan, token: ViewerTextReplaceToken): Promise<ViewerTextReplaceToken>;
}
export {};
