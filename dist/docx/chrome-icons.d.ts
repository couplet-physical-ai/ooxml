/** Small inline SVG icons for the window chrome, drawn with `currentColor` so they follow the theme. */
declare const paths: {
    readonly save: 'M4 3h9l3 3v11H4z M7 3v4h6V3 M7 17v-5h6v5';
    readonly undo: 'M8 5 4 9l4 4 M4 9h8a4 4 0 0 1 0 8H9';
    readonly redo: 'M12 5l4 4-4 4 M16 9H8a4 4 0 0 0 0 8h3';
    readonly search: 'M9 4a5 5 0 1 0 0 10A5 5 0 0 0 9 4z M13 13l4 4';
    readonly comment: 'M4 4h12v9H9l-4 3v-3H4z';
    readonly back: 'M12 4 6 10l6 6';
    readonly file: 'M6 3h6l4 4v10H6z M12 3v4h4';
    readonly folder: 'M3 6h5l2 2h7v8H3z';
    readonly copy: 'M7 7h9v10H7z M4 4h9v2 M4 4v10h2';
    readonly print: 'M6 8V3h8v5 M4 8h12v6h-2 M6 12h8v5H6z';
    readonly info: 'M10 3a7 7 0 1 0 0 14 7 7 0 0 0 0-14z M10 9v4 M10 6.5v.5';
    readonly warning: 'M10 3 2 17h16z M10 8v4 M10 14.5v.5';
    readonly pageView: 'M5 3h10v14H5z M8 7h4 M8 10h4';
    readonly webView: 'M3 5h14v10H3z M3 8h14';
    readonly settings: 'M10 7a3 3 0 1 0 0 6 3 3 0 0 0 0-6z M10 2v2 M10 16v2 M2 10h2 M16 10h2 M4.3 4.3l1.4 1.4 M14.3 14.3l1.4 1.4 M15.7 4.3l-1.4 1.4 M5.7 14.3l-1.4 1.4';
    readonly minus: 'M5 10h10';
    readonly plus: 'M5 10h10 M10 5v10';
};
export type ChromeIcon = keyof typeof paths;
export declare function icon(name: ChromeIcon): SVGSVGElement;
/** An icon button whose accessible name is `label` (localized later by `localizeElement`). */
export declare function iconButton(name: ChromeIcon, label: string, className?: string): HTMLButtonElement;
export {};
