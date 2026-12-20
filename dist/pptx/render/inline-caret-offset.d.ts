/** Remember where the caret goes when the editor for `elementId` next mounts. */
export declare function setPendingCaretOffset(elementId: string, offset: number): void;
/** The recorded offset, once; `null` when none, expired, or for another element's editor. */
export declare function takePendingCaretOffset(elementId?: string): number | null;
/** Whether an offset is waiting (without consuming it). */
export declare function hasPendingCaretOffset(): boolean;
/**
 * Collapse the selection at body offset `offset` of `el`, counted the way `readEditableText`
 * reads the surface (paragraph and line breaks are one character, list markers none).
 */
export declare function placeCaretAtTextOffset(el: HTMLElement, offset: number): boolean;
//# sourceMappingURL=inline-caret-offset.d.ts.map