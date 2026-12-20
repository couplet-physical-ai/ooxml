/**
 * Trusted 24x24 stroke geometry copied from the Lucide icon set (ISC licence,
 * https://lucide.dev) at the version the Vue binding uses. No host markup is inserted.
 */
export type LucideNode = readonly [tag: string, attrs: Readonly<Record<string, string>>];
export declare const LUCIDE_ICON_NODES: {
    readonly ellipsis: readonly [readonly ["circle", {
        readonly cx: '12';
        readonly cy: '12';
        readonly r: '1';
    }], readonly ["circle", {
        readonly cx: '19';
        readonly cy: '12';
        readonly r: '1';
    }], readonly ["circle", {
        readonly cx: '5';
        readonly cy: '12';
        readonly r: '1';
    }]];
    readonly menu: readonly [readonly ["path", {
        readonly d: 'M4 5h16';
    }], readonly ["path", {
        readonly d: 'M4 12h16';
    }], readonly ["path", {
        readonly d: 'M4 19h16';
    }]];
    readonly undo: readonly [readonly ["path", {
        readonly d: 'M3 7v6h6';
    }], readonly ["path", {
        readonly d: 'M21 17a9 9 0 0 0-9-9 9 9 0 0 0-6 2.3L3 13';
    }]];
    readonly redo: readonly [readonly ["path", {
        readonly d: 'M21 7v6h-6';
    }], readonly ["path", {
        readonly d: 'M3 17a9 9 0 0 1 9-9 9 9 0 0 1 6 2.3l3 2.7';
    }]];
    readonly sparkles: readonly [readonly ["path", {
        readonly d: 'M11.017 2.814a1 1 0 0 1 1.966 0l1.051 5.558a2 2 0 0 0 1.594 1.594l5.558 1.051a1 1 0 0 1 0 1.966l-5.558 1.051a2 2 0 0 0-1.594 1.594l-1.051 5.558a1 1 0 0 1-1.966 0l-1.051-5.558a2 2 0 0 0-1.594-1.594l-5.558-1.051a1 1 0 0 1 0-1.966l5.558-1.051a2 2 0 0 0 1.594-1.594z';
    }], readonly ["path", {
        readonly d: 'M20 2v4';
    }], readonly ["path", {
        readonly d: 'M22 4h-4';
    }], readonly ["circle", {
        readonly cx: '4';
        readonly cy: '20';
        readonly r: '2';
    }]];
    readonly download: readonly [readonly ["path", {
        readonly d: 'M12 15V3';
    }], readonly ["path", {
        readonly d: 'M21 15v4a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2v-4';
    }], readonly ["path", {
        readonly d: 'm7 10 5 5 5-5';
    }]];
    readonly presentation: readonly [readonly ["path", {
        readonly d: 'M2 3h20';
    }], readonly ["path", {
        readonly d: 'M21 3v11a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2V3';
    }], readonly ["path", {
        readonly d: 'm7 21 5-5 5 5';
    }]];
    readonly 'share-2': readonly [readonly ["circle", {
        readonly cx: '18';
        readonly cy: '5';
        readonly r: '3';
    }], readonly ["circle", {
        readonly cx: '6';
        readonly cy: '12';
        readonly r: '3';
    }], readonly ["circle", {
        readonly cx: '18';
        readonly cy: '19';
        readonly r: '3';
    }], readonly ["line", {
        readonly x1: '8.59';
        readonly x2: '15.42';
        readonly y1: '13.51';
        readonly y2: '17.49';
    }], readonly ["line", {
        readonly x1: '15.41';
        readonly x2: '8.59';
        readonly y1: '6.51';
        readonly y2: '10.49';
    }]];
    readonly layers: readonly [readonly ["path", {
        readonly d: 'M12.83 2.18a2 2 0 0 0-1.66 0L2.6 6.08a1 1 0 0 0 0 1.83l8.58 3.91a2 2 0 0 0 1.66 0l8.58-3.9a1 1 0 0 0 0-1.83z';
    }], readonly ["path", {
        readonly d: 'M2 12a1 1 0 0 0 .58.91l8.6 3.91a2 2 0 0 0 1.65 0l8.58-3.9A1 1 0 0 0 22 12';
    }], readonly ["path", {
        readonly d: 'M2 17a1 1 0 0 0 .58.91l8.6 3.91a2 2 0 0 0 1.65 0l8.58-3.9A1 1 0 0 0 22 17';
    }]];
    readonly plus: readonly [readonly ["path", {
        readonly d: 'M5 12h14';
    }], readonly ["path", {
        readonly d: 'M12 5v14';
    }]];
    readonly 'settings-2': readonly [readonly ["path", {
        readonly d: 'M14 17H5';
    }], readonly ["path", {
        readonly d: 'M19 7h-9';
    }], readonly ["circle", {
        readonly cx: '17';
        readonly cy: '17';
        readonly r: '3';
    }], readonly ["circle", {
        readonly cx: '7';
        readonly cy: '7';
        readonly r: '3';
    }]];
    readonly 'message-square': readonly [readonly ["path", {
        readonly d: 'M22 17a2 2 0 0 1-2 2H6.828a2 2 0 0 0-1.414.586l-2.202 2.202A.71.71 0 0 1 2 21.286V5a2 2 0 0 1 2-2h16a2 2 0 0 1 2 2z';
    }]];
    readonly 'sticky-note': readonly [readonly ["path", {
        readonly d: 'M21 9a2.4 2.4 0 0 0-.706-1.706l-3.588-3.588A2.4 2.4 0 0 0 15 3H5a2 2 0 0 0-2 2v14a2 2 0 0 0 2 2h14a2 2 0 0 0 2-2z';
    }], readonly ["path", {
        readonly d: 'M15 3v5a1 1 0 0 0 1 1h5';
    }]];
    readonly 'chevron-left': readonly [readonly ["path", {
        readonly d: 'm15 18-6-6 6-6';
    }]];
    readonly 'chevron-right': readonly [readonly ["path", {
        readonly d: 'm9 18 6-6-6-6';
    }]];
    readonly 'chevron-down': readonly [readonly ["path", {
        readonly d: 'm6 9 6 6 6-6';
    }]];
    readonly timer: readonly [readonly ["line", {
        readonly x1: '10';
        readonly x2: '14';
        readonly y1: '2';
        readonly y2: '2';
    }], readonly ["line", {
        readonly x1: '12';
        readonly x2: '15';
        readonly y1: '14';
        readonly y2: '11';
    }], readonly ["circle", {
        readonly cx: '12';
        readonly cy: '14';
        readonly r: '8';
    }]];
    readonly 'mouse-pointer-2': readonly [readonly ["path", {
        readonly d: 'M4.037 4.688a.495.495 0 0 1 .651-.651l16 6.5a.5.5 0 0 1-.063.947l-6.124 1.58a2 2 0 0 0-1.438 1.435l-1.579 6.126a.5.5 0 0 1-.947.063z';
    }]];
    readonly 'pen-tool': readonly [readonly ["path", {
        readonly d: 'M15.707 21.293a1 1 0 0 1-1.414 0l-1.586-1.586a1 1 0 0 1 0-1.414l5.586-5.586a1 1 0 0 1 1.414 0l1.586 1.586a1 1 0 0 1 0 1.414z';
    }], readonly ["path", {
        readonly d: 'm18 13-1.375-6.874a1 1 0 0 0-.746-.776L3.235 2.028a1 1 0 0 0-1.207 1.207L5.35 15.879a1 1 0 0 0 .776.746L13 18';
    }], readonly ["path", {
        readonly d: 'm2.3 2.3 7.286 7.286';
    }], readonly ["circle", {
        readonly cx: '11';
        readonly cy: '11';
        readonly r: '2';
    }]];
    readonly highlighter: readonly [readonly ["path", {
        readonly d: 'm9 11-6 6v3h9l3-3';
    }], readonly ["path", {
        readonly d: 'm22 12-4.6 4.6a2 2 0 0 1-2.8 0l-5.2-5.2a2 2 0 0 1 0-2.8L14 4';
    }]];
    readonly eraser: readonly [readonly ["path", {
        readonly d: 'M21 21H8a2 2 0 0 1-1.42-.587l-3.994-3.999a2 2 0 0 1 0-2.828l10-10a2 2 0 0 1 2.829 0l5.999 6a2 2 0 0 1 0 2.828L12.834 21';
    }], readonly ["path", {
        readonly d: 'm5.082 11.09 8.828 8.828';
    }]];
    readonly 'trash-2': readonly [readonly ["path", {
        readonly d: 'M10 11v6';
    }], readonly ["path", {
        readonly d: 'M14 11v6';
    }], readonly ["path", {
        readonly d: 'M19 6v14a2 2 0 0 1-2 2H7a2 2 0 0 1-2-2V6';
    }], readonly ["path", {
        readonly d: 'M3 6h18';
    }], readonly ["path", {
        readonly d: 'M8 6V4a2 2 0 0 1 2-2h4a2 2 0 0 1 2 2v2';
    }]];
    readonly 'panel-right': readonly [readonly ["rect", {
        readonly width: '18';
        readonly height: '18';
        readonly x: '3';
        readonly y: '3';
        readonly rx: '2';
    }], readonly ["path", {
        readonly d: 'M15 3v18';
    }]];
    readonly x: readonly [readonly ["path", {
        readonly d: 'M18 6 6 18';
    }], readonly ["path", {
        readonly d: 'm6 6 12 12';
    }]];
    readonly pause: readonly [readonly ["rect", {
        readonly x: '14';
        readonly y: '3';
        readonly width: '5';
        readonly height: '18';
        readonly rx: '1';
    }], readonly ["rect", {
        readonly x: '5';
        readonly y: '3';
        readonly width: '5';
        readonly height: '18';
        readonly rx: '1';
    }]];
    readonly play: readonly [readonly ["path", {
        readonly d: 'M5 5a2 2 0 0 1 3.008-1.728l11.997 6.998a2 2 0 0 1 .003 3.458l-12 7A2 2 0 0 1 5 19z';
    }]];
    readonly 'circle-pause': readonly [readonly ["circle", {
        readonly cx: '12';
        readonly cy: '12';
        readonly r: '10';
    }], readonly ["line", {
        readonly x1: '10';
        readonly x2: '10';
        readonly y1: '15';
        readonly y2: '9';
    }], readonly ["line", {
        readonly x1: '14';
        readonly x2: '14';
        readonly y1: '15';
        readonly y2: '9';
    }]];
    readonly 'circle-play': readonly [readonly ["path", {
        readonly d: 'M9 9.003a1 1 0 0 1 1.517-.859l4.997 2.997a1 1 0 0 1 0 1.718l-4.997 2.997A1 1 0 0 1 9 14.996z';
    }], readonly ["circle", {
        readonly cx: '12';
        readonly cy: '12';
        readonly r: '10';
    }]];
    readonly 'rotate-ccw': readonly [readonly ["path", {
        readonly d: 'M3 12a9 9 0 1 0 9-9 9.75 9.75 0 0 0-6.74 2.74L3 8';
    }], readonly ["path", {
        readonly d: 'M3 3v5h5';
    }]];
    readonly 'grid-2x2': readonly [readonly ["path", {
        readonly d: 'M12 3v18';
    }], readonly ["path", {
        readonly d: 'M3 12h18';
    }], readonly ["rect", {
        readonly x: '3';
        readonly y: '3';
        readonly width: '18';
        readonly height: '18';
        readonly rx: '2';
    }]];
    readonly 'zoom-in': readonly [readonly ["circle", {
        readonly cx: '11';
        readonly cy: '11';
        readonly r: '8';
    }], readonly ["line", {
        readonly x1: '21';
        readonly x2: '16.65';
        readonly y1: '21';
        readonly y2: '16.65';
    }], readonly ["line", {
        readonly x1: '11';
        readonly x2: '11';
        readonly y1: '8';
        readonly y2: '14';
    }], readonly ["line", {
        readonly x1: '8';
        readonly x2: '14';
        readonly y1: '11';
        readonly y2: '11';
    }]];
    readonly 'zoom-out': readonly [readonly ["circle", {
        readonly cx: '11';
        readonly cy: '11';
        readonly r: '8';
    }], readonly ["line", {
        readonly x1: '21';
        readonly x2: '16.65';
        readonly y1: '21';
        readonly y2: '16.65';
    }], readonly ["line", {
        readonly x1: '8';
        readonly x2: '14';
        readonly y1: '11';
        readonly y2: '11';
    }]];
    readonly scan: readonly [readonly ["path", {
        readonly d: 'M3 7V5a2 2 0 0 1 2-2h2';
    }], readonly ["path", {
        readonly d: 'M17 3h2a2 2 0 0 1 2 2v2';
    }], readonly ["path", {
        readonly d: 'M21 17v2a2 2 0 0 1-2 2h-2';
    }], readonly ["path", {
        readonly d: 'M7 21H5a2 2 0 0 1-2-2v-2';
    }]];
    readonly captions: readonly [readonly ["rect", {
        readonly width: '18';
        readonly height: '14';
        readonly x: '3';
        readonly y: '5';
        readonly rx: '2';
        readonly ry: '2';
    }], readonly ["path", {
        readonly d: 'M7 15h4M15 15h2M7 11h2M13 11h4';
    }]];
    readonly monitor: readonly [readonly ["rect", {
        readonly width: '20';
        readonly height: '14';
        readonly x: '2';
        readonly y: '3';
        readonly rx: '2';
    }], readonly ["line", {
        readonly x1: '8';
        readonly x2: '16';
        readonly y1: '21';
        readonly y2: '21';
    }], readonly ["line", {
        readonly x1: '12';
        readonly x2: '12';
        readonly y1: '17';
        readonly y2: '21';
    }]];
    readonly 'monitor-off': readonly [readonly ["path", {
        readonly d: 'M12 17v4';
    }], readonly ["path", {
        readonly d: 'M17 17H4a2 2 0 0 1-2-2V5a2 2 0 0 1 1.184-1.826';
    }], readonly ["path", {
        readonly d: 'm2 2 20 20';
    }], readonly ["path", {
        readonly d: 'M8 21h8';
    }], readonly ["path", {
        readonly d: 'M8.656 3H20a2 2 0 0 1 2 2v10a2 2 0 0 1-.293 1.042';
    }]];
    readonly 'arrow-left-right': readonly [readonly ["path", {
        readonly d: 'M8 3 4 7l4 4';
    }], readonly ["path", {
        readonly d: 'M4 7h16';
    }], readonly ["path", {
        readonly d: 'm16 21 4-4-4-4';
    }], readonly ["path", {
        readonly d: 'M20 17H4';
    }]];
    readonly 'align-vertical-justify-center': readonly [readonly ["rect", {
        readonly width: '14';
        readonly height: '6';
        readonly x: '5';
        readonly y: '16';
        readonly rx: '2';
    }], readonly ["rect", {
        readonly width: '10';
        readonly height: '6';
        readonly x: '7';
        readonly y: '2';
        readonly rx: '2';
    }], readonly ["path", {
        readonly d: 'M2 12h20';
    }]];
};
//# sourceMappingURL=lucide-icons.d.ts.map