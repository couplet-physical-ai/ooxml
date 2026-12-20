/**
 * Opens the shape gallery under `anchor`. `onPick` receives the preset; the caller then lets the
 * user draw it on the page. Arrow keys move through the cells and Enter chooses.
 */
export declare function openShapePicker(anchor: HTMLElement, onPick: (preset: string) => void, onClose: () => void): void;
