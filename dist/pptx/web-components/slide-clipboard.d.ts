export interface PptxUiSlideClipboardElement extends HTMLElement {
    copyAction: (() => Promise<void>) | undefined;
    pasteAction: (() => Promise<void>) | undefined;
    labels: {
        copy: string;
        paste: string;
        copied: string;
        pasted: string;
    };
}
export declare function slideClipboardLabels(t: (key: string) => string): PptxUiSlideClipboardElement['labels'];
/** Shared async system-clipboard actions, with visible permission and import failures. */
export declare function definePptxSlideClipboard(registry: CustomElementRegistry): void;
//# sourceMappingURL=slide-clipboard.d.ts.map