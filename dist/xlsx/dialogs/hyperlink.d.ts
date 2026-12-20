import { type Hyperlink } from 'ooxml-core/xlsx';
import { type HyperlinkRejection } from 'ooxml-core/opc';
import type { EditorContext } from 'ooxml-core/xlsx/ui';
/** The English message shown when the policy refuses to store an address, by reason. */
export declare const HYPERLINK_REJECTIONS: Readonly<Record<HyperlinkRejection, string>>;
/**
 * The address to store (`www.` gains `https://`), or the reason it may not be stored
 * (javascript:, data:, a disguised scheme, ...).
 */
export declare function checkAddress(text: string): {
    href: string;
} | {
    reason: HyperlinkRejection;
};
export declare function safeAddress(text: string): string | undefined;
export declare function hyperlinkDialog(ctx: EditorContext): Promise<Omit<Hyperlink, 'range'> | null | undefined>;
