/** A trusted icon: SVG path data in a 20x20 box. Hosts never inject markup. */
export interface OfficeIcon {
    d: string;
    /** Defaults to `0 0 20 20`. */
    viewBox?: string;
}
/** Register or replace an icon. Returns false for an empty name or path. */
export declare function registerIcon(name: string, icon: OfficeIcon | string): boolean;
export declare function getIcon(name: string | null | undefined): OfficeIcon | undefined;
export declare function listIcons(): string[];
export declare function createIconSvg(doc: Document): SVGSVGElement;
/** Fill an `<svg>` with a registered icon (empty when unknown). Used by every control. */
export declare function paintIcon(svg: SVGElement, name: string | null | undefined): boolean;
