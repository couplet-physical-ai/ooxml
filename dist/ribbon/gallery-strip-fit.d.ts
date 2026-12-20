/**
 * An inline gallery strip that a narrow ribbon caps (`--office-ribbon-strip-max`) clips its last
 * tiles. Office shows fewer tiles there, with the rest behind More, so a clipped tile is hidden
 * (`data-strip-clipped`, `visibility: hidden`): it leaves the tab order and the accessibility
 * tree and no longer sits, invisible but hit-testable, past the end of its ribbon group.
 * Visibility does not change layout, so marking tiles never resizes the strip again.
 */
export declare const STRIP_CLIPPED_ATTRIBUTE = "data-strip-clipped";
/** Mark the tiles of `strip` that reach past either inline edge of its box. */
export declare function markClippedTiles(strip: HTMLElement): void;
/** Keeps one strip's clipped tiles marked as the strip resizes; `observe` follows a new strip. */
export declare class StripFit {
    #private;
    observe(strip: HTMLElement | null): void;
    disconnect(): void;
}
