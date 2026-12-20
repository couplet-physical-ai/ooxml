import type { ViewerState } from './controller.js';
/**
 * The drawing window: renders the current page, owns its resources, lists compatibility notes
 * and marks the selection (revealing search hits). An unrelated page update can retain the
 * current page SVG and its resources.
 */
export declare class ViewerCanvas {
    #private;
    private readonly viewport;
    private readonly notes;
    private readonly notesPanel;
    private readonly inspector;
    /** Wording for a connector's description, in the viewer's language. */
    private readonly connectorText;
    constructor(viewport: HTMLElement, notes: HTMLUListElement, notesPanel: HTMLElement, inspector: HTMLElement, 
    /** Wording for a connector's description, in the viewer's language. */
    connectorText?: (from: string, to: string) => string);
    get warnings(): readonly string[];
    /** Force the next render to redraw the page (fonts loaded, element reconnected). */
    invalidate(): void;
    /** Release page resources and forget selection and search memory. */
    dispose(): void;
    /** Returns true when the page itself was re-rendered. */
    render(state: ViewerState): boolean;
}
