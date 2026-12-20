/** Whether `node` is `scope` or inside it, looking through shadow roots to their hosts. */
export declare function composedWithin(node: Node | undefined, scope: Node): boolean;
/** The focused element, resolved through nested open shadow roots. */
export declare function deepActiveElement(root: Document | ShadowRoot): Element | null;
