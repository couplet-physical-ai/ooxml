/** Read the browser's data synchronously. Load the converter only when the
 * clipboard supplies RTF without HTML. Keep plain text as the fallback. */
export declare function clipboardRtf(data: DataTransfer | null, html: string, plain: string, textOnly?: boolean): Promise<{
    html: string;
    text: string;
}> | undefined;
export declare function readClipboardRtf(source: string, plain?: string): Promise<{
    html: string;
    text: string;
} | {
    html: string;
    text: string;
}> | undefined;
