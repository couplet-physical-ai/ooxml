import { orderFrom, type EditorContext } from 'ooxml-core/xlsx/ui';
export interface FindReplaceProps {
    tab?: 'find' | 'replace';
}
export { orderFrom };
export declare function openFindReplace(ctx: EditorContext, props?: FindReplaceProps): Promise<number | undefined>;
