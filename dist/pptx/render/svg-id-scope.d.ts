/** Scopes every reference inside `root` (and `root` itself). */
export declare function scopeSvgIds(root: Element | Document): void;
/**
 * Starts scoping the ids of `doc` (idempotent, reference counted). Returns a
 * function that releases it.
 */
export declare function installSvgIdScope(doc?: Document): () => void;
//# sourceMappingURL=svg-id-scope.d.ts.map