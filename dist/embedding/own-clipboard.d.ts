/** True when the clipboard event or drag comes from a field outside the document's content. */
export declare function hasOwnClipboard(event: Event): boolean;
/**
 * Copy off: a drag is a copy to whatever it is dropped on. A product's own drags (`own`, ids for
 * a drop inside the editor) keep their data and lose any text the browser added; a drag of
 * selected text, a link or a picture does not start.
 */
export declare function refuseDragOut(event: DragEvent, own: (type: string) => boolean): void;
