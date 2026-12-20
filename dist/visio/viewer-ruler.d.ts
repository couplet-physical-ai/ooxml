/**
 * Visio's rulers: inch scales along the top and left of the drawing window with 0 at the page's
 * left and bottom edges (vertical values grow upward, as in Visio). Drawn by the shared
 * `office-ui-ruler`; this module only lays them out and says where zero is. The page's Ruler &
 * Grid settings move zero (`RulerLook.originX`/`originY`, page inches from the lower-left corner)
 * and thin the subdivisions.
 */
export interface RulerLook {
    originX: number;
    originY: number;
    /** Share of the subdivisions shown, 1 for Fine. */
    densityX: number;
    densityY: number;
}
export interface Rulers {
    element: HTMLElement;
    render(visible: boolean, zoom: number, look?: RulerLook): void;
    wire(): () => void;
}
/** Wraps the viewport in a grid with a corner, a top ruler and a left ruler. */
export declare function createRulers(viewport: HTMLElement): Rulers;
