/** A Presentation Mode command produced by one key press. */
export type PresentationKeyAction = {
    type: 'next';
} | {
    type: 'previous';
} | {
    type: 'first';
} | {
    type: 'last';
}
/** Jump to a 1-based foreground page number typed before Enter. */
 | {
    type: 'goto';
    page: number;
} | {
    type: 'exit';
}
/** A digit was added to the pending page number. */
 | {
    type: 'buffering';
    digits: string;
} | {
    type: 'none';
};
/** Digits typed so far for "type a page number, then Enter". One per running presentation. */
export interface PresentationKeyBuffer {
    digits: string;
}
/**
 * Visio's Presentation Mode keys: Right, Down, Page Down, Space and Enter advance; Left, Up,
 * Page Up and Backspace go back; Home and End jump to the first and last page; Escape exits;
 * digits then Enter jump to that page. Chords are left alone. The PowerPoint slide-show map
 * (`pptx/render/presentation-keymap`) adds pens, screens and menus Visio does not have, and
 * lives in the separately compiled pptx project, so Visio keeps this small map.
 */
export declare function mapPresentationKey(event: {
    key: string;
    ctrlKey?: boolean;
    metaKey?: boolean;
    altKey?: boolean;
}, buffer: PresentationKeyBuffer): PresentationKeyAction;
