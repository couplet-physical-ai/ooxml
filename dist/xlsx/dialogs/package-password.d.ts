import type { EditorContext } from 'ooxml-core/xlsx/ui';
/** Passwords stay in memory for the current workbook and are never persisted in settings. */
export declare function packagePassword(ctx: EditorContext, saving?: boolean): Promise<string | undefined>;
