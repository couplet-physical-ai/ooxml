/** Which Lucide glyph each phone-bar slot draws (the same ones the bindings used). */
export declare const MOBILE_ICON_NAMES: {
    readonly menu: 'menu';
    readonly undo: 'undo';
    readonly redo: 'redo';
    readonly ai: 'sparkles';
    readonly save: 'download';
    readonly present: 'presentation';
    readonly share: 'share-2';
    readonly slides: 'layers';
    readonly insert: 'plus';
    readonly inspector: 'settings-2';
    readonly comments: 'message-square';
    readonly notes: 'sticky-note';
};
export type MobileIcon = keyof typeof MOBILE_ICON_NAMES;
export declare function createMobileIcon(doc: Document, icon: MobileIcon): SVGSVGElement;
//# sourceMappingURL=mobile-chrome-icons.d.ts.map