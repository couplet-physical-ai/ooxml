import type { PageSetup } from 'ooxml-core/xlsx';
import type { EditorContext } from 'ooxml-core/xlsx/ui';
export interface PageSetupProps {
    tab?: 'page' | 'margins' | 'header' | 'sheet';
}
export declare function openPageSetup(ctx: EditorContext, props?: PageSetupProps): Promise<Partial<PageSetup> | undefined>;
