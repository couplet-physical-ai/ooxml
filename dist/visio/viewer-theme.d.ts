import { type VisioThemeColors, type VisioThemeMode } from 'ooxml-core/visio/ui';
/**
 * The host theme of one `<visio-viewer>`: `theme` scopes the shared `--office-*` tokens through
 * the host's own `data-office-theme`, and `themeColors` sets `--vv-*` overrides inline. Neither
 * touches the drawing, the page's theme or the viewer's mounted state.
 */
export declare class ViewerTheme {
    #private;
    private readonly host;
    constructor(host: HTMLElement);
    get mode(): VisioThemeMode;
    set mode(value: VisioThemeMode | null | undefined);
    get colors(): VisioThemeColors | null;
    set colors(value: VisioThemeColors | null | undefined);
}
/** Whether `element` sits in a dark Office theme: its nearest scope, then the document's. */
export declare function inDarkOfficeTheme(element: Element): boolean;
