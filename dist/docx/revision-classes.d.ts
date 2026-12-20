/**
 * The classes Draft view puts on tracked insertions, deletions and moves (`review-display.ts`,
 * `review-schema.ts`), shared by Print Layout so a host styles both views with the same selectors.
 */
export declare const REVISION_CLASSES: Readonly<Record<string, string>>;
/** Adds the Draft view classes of a tracked change of kind `kind` to `element`. */
export declare function addRevisionClasses(element: Element, kind: string): void;
