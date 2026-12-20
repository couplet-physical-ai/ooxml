import type { ExternalLink, Workbook } from 'ooxml-core/xlsx';
import { type EditorContext } from 'ooxml-core/xlsx/ui';
/** A local selection supplies this link's contents only. Pointing the workbook
 * at a different file belongs to Change Source. */
export declare function pickLinkFile(ctx: EditorContext, link: ExternalLink): Promise<{
    bytes: Uint8Array;
    name: string;
} | undefined>;
/** Inspect only the explicitly requested file, without changing the current
 * workbook's link cache. A picked file says nothing about a remote path. */
export declare function inspectLink(ctx: EditorContext, workbook: Workbook, index: number, link: ExternalLink, open: boolean, current: () => boolean): Promise<string | undefined>;
