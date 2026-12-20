/** Adds or replaces a 24x24 line icon for ribbon commands. Returns false for an empty name or path. */
export declare function registerRibbonIcon(name: string, path: string): boolean;
export declare function hasRibbonIcon(name: string | undefined): boolean;
/**
 * An `<svg>` for `name` at `size` CSS pixels: a ribbon icon (24-unit grid) or, failing that, an
 * ooxml-ui icon (20-unit grid, registered with `registerIcon`). Unknown names draw nothing.
 */
export declare function ribbonIcon(doc: Document, name: string | undefined, size?: number): SVGSVGElement;
