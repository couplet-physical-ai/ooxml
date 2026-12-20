/** The shared frame and dismissal behavior for a product's drawing list. */
export declare function selectionPaneFrame(doc: Document, dismiss: () => void): {
    element: HTMLElement;
    heading: HTMLHeadingElement;
    close: HTMLButtonElement;
    list: HTMLUListElement;
    hide: () => void;
};
