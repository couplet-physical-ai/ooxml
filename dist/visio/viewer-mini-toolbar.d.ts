/**
 * Visio's Mini Toolbar: the text formatting commands of Home (font, size, grow, shrink, bold,
 * italic, underline, alignment) in a floating bar beside the shape you right-click or the text you
 * select. Its buttons emit the same typed actions as the ribbon's, so formatting is applied by the
 * one code path; their state (pressed, disabled) and the font and size lists are copied from the
 * ribbon's own controls after every render, never worked out a second time. It never takes focus,
 * so a text edit in progress stays where it is.
 */
export declare class ViewerMiniToolbar {
    #private;
    readonly element: HTMLElement;
    constructor(root: ShadowRoot, ribbon: HTMLElement);
    /** The Mini Toolbar option: switched off, the bar never shows. */
    set enabled(value: boolean);
    get visible(): boolean;
    /** Copy the state of the ribbon's controls onto the bar's. */
    sync(): void;
    /**
     * Show the bar above (`x`, `y`), the pointer or the top of the selection, in viewport pixels;
     * below it when there is no room above. `avoid` is the context menu opened with it: the bar
     * goes above that menu (or below it), as Office shows it, never over it. Nothing shows when the
     * option is off or no command can act on the selection.
     */
    showAt(x: number, y: number, avoid?: DOMRect): void;
    hide(): void;
    /**
     * Dismiss on a press elsewhere, Escape, scrolling or zooming the drawing, and when focus leaves
     * the page. Returns what removes the listeners.
     */
    wire(viewport: HTMLElement): () => void;
}
