import type { EditorContext } from 'ooxml-core/xlsx/ui';
export interface Top10Props {
    col?: number;
}
export declare function openTop10Filter(ctx: EditorContext, props: Top10Props): Promise<boolean | undefined>;
