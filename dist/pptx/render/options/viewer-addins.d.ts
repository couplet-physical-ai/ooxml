/**
 * Options > Add-ins pane model: the viewer's optional capability modules,
 * presented the way PowerPoint lists COM add-ins (name / location / type,
 * grouped by active state). Bindings supply the runtime availability flags.
 */
export type ViewerAddinType = 'renderer' | 'converter' | 'collaboration' | 'localization';
export interface ViewerAddinDefinition {
    id: string;
    nameKey: string;
    descriptionKey: string;
    type: ViewerAddinType;
    /** Package or module the capability ships in. */
    location: string;
}
export interface ViewerAddinStatus {
    /** Addin id -> whether the capability is active in this host. */
    [addinId: string]: boolean | undefined;
}
export interface ViewerAddinRow extends ViewerAddinDefinition {
    active: boolean;
}
export declare const VIEWER_ADDIN_CATALOG: readonly ViewerAddinDefinition[];
/** Rows for the Add-ins table, split into active/inactive by the host's status flags. */
export declare function resolveViewerAddinRows(status?: ViewerAddinStatus): ViewerAddinRow[];
/**
 * Build an Add-ins status map from the runtime signals every binding can
 * cheaply read: Options > Advanced > "Disable 3D rendering" (gates the two
 * three.js-backed renderers) and whether a collaboration session is live.
 * The remaining catalog entries (EMF/MTX converters, locales) have no
 * runtime on/off switch, so they are left out and fall back to `active: true`
 * in {@link resolveViewerAddinRows}.
 */
export declare function resolveViewerAddinStatus(disable3DRendering: boolean, collaborationActive: boolean): ViewerAddinStatus;
//# sourceMappingURL=viewer-addins.d.ts.map