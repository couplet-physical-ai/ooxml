export declare const MODAL_FOCUSABLE_SELECTOR: string;
/**
 * Tabbable elements of `panel` in the order Tab visits them, reaching into open shadow roots.
 * Only laid-out elements count; with no layout at all (a test DOM) every candidate does.
 */
export declare function modalFocusableElements(panel: HTMLElement): HTMLElement[];
/** The focused element of `doc`, resolved through nested open shadow roots. */
export declare function modalActiveElement(root: Document | ShadowRoot): Element | null;
/** Whether focus has returned to a modal that is still open. */
export declare function isModalFocused(doc: Document): boolean;
/** `panel.contains` across shadow boundaries and slots. */
export declare function containsComposed(panel: Element, node: Node | null): boolean;
