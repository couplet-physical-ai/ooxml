/**
 * Keep thin strokes and borders at least ONE DEVICE PIXEL wide on screen.
 *
 * PowerPoint never paints a line thinner than one device pixel: a 0.1 pt and a
 * 1 pt line both come out as a solid, full-colour hairline at fit zoom. The
 * viewer lays a slide out at its authored size and then shrinks it with
 * `transform: scale(...)`, so a stroke that is already under a pixel gets
 * thinner still and the rasteriser anti-aliases it towards the background
 * (faint grey, or gone).
 *
 * The fix is split in two so it costs nothing where it does not apply:
 *
 *  - A slide STAGE (the element carrying the `scale()` transform) publishes
 *    {@link DEVICE_PX_VAR}: one device pixel expressed in the stage's own,
 *    unscaled slide pixels, `1px / (scale * devicePixelRatio)`. The ratio comes
 *    from {@link DEVICE_PIXEL_RATIO_VAR} on the root element, which
 *    {@link deviceStrokeStageStyle} keeps current (a `resolution` media query
 *    fires when the user zooms the browser or moves the window to another
 *    screen), so a binding does not have to re-render on a ratio change.
 *  - Every on-screen stroke / border width is written as
 *    `max(<authored>px, var(--pptx-device-px, 0px))` ({@link screenStrokeWidth}).
 *    Where the variable is unset (anything that is not inside a stage) the
 *    fallback is `0px` and the authored width is used verbatim; once the real
 *    width exceeds one device pixel `max()` picks it, so nothing changes.
 *
 * Export keeps authored widths: the capture clone pass
 * ({@link neutralizeDeviceStrokes}, run by `prepareExportClone`) and the
 * `foreignObject` computed-style read ({@link withAuthoredStrokeWidths}) pin
 * the variable to `0px`. The SVG exporter, print-to-SVG and saving never see
 * these styles at all: they work from the document model.
 *
 * Width `0` (and a non-finite width) stays `0`: a line the deck does not paint
 * must not be invented as a hairline.
 *
 * @module render/device-pixel-stroke
 */
import type { DeviceBox } from './device-pixel-exact.js';
/** One device pixel in the enclosing stage's unscaled slide pixels. */
export declare const DEVICE_PX_VAR = "--pptx-device-px";
/** `window.devicePixelRatio`, mirrored onto the root element as a plain number. */
export declare const DEVICE_PIXEL_RATIO_VAR = "--pptx-dpr";
/**
 * The on-screen CSS width of a stroke or border authored `width` slide pixels
 * wide, the way PowerPoint paints it: a WHOLE number of device pixels, at least
 * one. PowerPoint's own exports (measured at 1280, 1366 and 1920 px wide) draw
 * a line `max(1, round(width_pt * px_per_pt))` pixels thick with no
 * anti-aliased fringe: 0.25 to 1 pt at 1280 px are all 1 px, 1.5 pt is 2 px,
 * 2 pt is 3 px; 2.25 pt at 1920 px is 5 px (ties round up). Outside a stage the
 * authored width is used as is, or `minOutsideStage` when that is larger. `'0px'` for a missing, zero, negative or
 * non-finite width.
 *
 * Must be written as a CSS PROPERTY (an inline `style`), not an SVG
 * presentation attribute: attributes cannot hold `var()`, `max()` or `round()`.
 * Keep the plain numeric attribute next to it for consumers that read
 * attributes.
 */
export declare function screenStrokeWidth(width: number | undefined, minOutsideStage?: number): string;
/**
 * The shift (a CSS length) that puts a stroke of authored `width`, centred on
 * `coord` (slide px, along the axis the stroke is thin in), where PowerPoint's
 * export puts it: the stroke's near edge on the device pixel
 * `round(coord) - floor(n / 2)` for an `n` device pixel wide stroke, so a 1 px
 * line fills exactly one pixel row instead of straddling two. Add it as a
 * `translate` to an axis-aligned stroke only; diagonals stay anti-aliased in
 * PowerPoint too.
 *
 * `coord` is the stroke's position in the STAGE (the scaled element's own
 * coordinate space), which is where the device-pixel step is defined.
 */
export declare function snappedStrokeShift(coord: number, width: number | undefined): string;
/**
 * The `transform` that snaps an axis-aligned stroke of `width` to the device
 * grid (see {@link snappedStrokeShift}): `axis` is the direction the stroke
 * RUNS in, so a horizontal line (`'h'`) shifts in y only, a vertical one
 * (`'v'`) in x only, and an outline whose edges all need it (`'box'`) in both.
 * `x`/`y` are the stroke's position in the stage.
 *
 * A `'box'` given its `size` snaps the far edges too: PowerPoint rounds every
 * edge on its own, so the right and bottom edges land on `round(x + w)` and
 * `round(y + h)`, not at the near edge's shift plus the authored size. That is
 * a translate to the near edge and a scale by `(w + farShift - nearShift) / w`:
 * a fraction of a device pixel over the whole rectangle, so the stroke width
 * stays within a fraction of a percent. Without a size only the top and left
 * edges are snapped.
 *
 * `x`, `y` and `size` are the element's box as the model lays it out (whole
 * pixels). `exact` is the box PowerPoint positions it at (see
 * {@link exactDeviceBox}); the snap rounds THAT, so a stroke lands on the same
 * device pixel as in PowerPoint instead of one off whenever the model's whole
 * pixel differs from the real position.
 */
export declare function snappedStrokeTransform(axis: 'h' | 'v' | 'box', x: number, y: number, width: number | undefined, size?: {
    width: number;
    height: number;
}, exact?: DeviceBox, alongDashed?: boolean): string | undefined;
/**
 * The on-screen CSS width of a `border-width`: never under one device pixel
 * inside a stage, the authored width anywhere else. Unlike
 * {@link screenStrokeWidth} it is NOT rounded to whole device pixels: Chromium
 * snaps a CSS border to whole pixels in the element's own (unscaled) layout
 * space, and a width rounded to a device pixel of a scaled stage (0.94 px at a
 * scale of 1.0667, say) lands under one layout pixel there and can drop out or
 * move a row, where `max()` leaves the snap to the browser.
 */
export declare function screenBorderWidth(width: number | undefined): string;
/**
 * A CSS `border` shorthand whose width is {@link screenBorderWidth}; a missing
 * `style` is `solid`.
 */
export declare function screenBorder(width: number, style: string | undefined, color: string): string;
interface DevicePixelRatioWindow {
    devicePixelRatio?: number;
    document?: {
        documentElement?: {
            style?: {
                setProperty(name: string, value: string): void;
            };
        };
    };
    matchMedia?: (query: string) => {
        addEventListener?: (type: 'change', listener: () => void, options?: {
            once?: boolean;
        }) => void;
    };
}
/**
 * Mirror `devicePixelRatio` onto the root element as {@link DEVICE_PIXEL_RATIO_VAR}
 * and keep it current. Idempotent per window; a no-op outside a browser.
 */
export declare function watchDevicePixelRatio(win?: DevicePixelRatioWindow | undefined): void;
/**
 * The custom property a slide stage scaled by `scale` publishes so the strokes
 * inside it can resolve one device pixel (see the module comment). Also makes
 * sure the root carries the live device-pixel ratio.
 *
 * Returns an empty map for a non-positive or non-finite scale, which leaves
 * authored widths in place.
 */
export declare function deviceStrokeStageStyle(scale: number): Record<string, string>;
type StyledElement = Element & ElementCSSInlineStyle;
/**
 * Pin {@link DEVICE_PX_VAR} to `0px` on `root` and on every nested stage, so
 * the subtree paints authored widths. For a capture clone, where nothing needs
 * restoring (html2canvas clones the whole document, so a stage ANCESTOR of the
 * captured element is still there and is overridden at `root`).
 */
export declare function neutralizeDeviceStrokes(root: StyledElement): void;
/**
 * Run `read` with the LIVE subtree temporarily at authored widths, then put
 * {@link DEVICE_PX_VAR} back exactly as it was on every touched element. For
 * export paths that copy computed styles from the live tree; the swap is
 * synchronous, so no frame is painted in between.
 *
 * Only the variable is saved and restored, never the whole `style`
 * attribute: the attribute is the browser's serialisation of the inline
 * declarations, which rounds numbers (Chromium writes a framework-set
 * `scale(0.9958333)` back as `scale(0.995833)`). Re-parsing it would shift
 * the live stage's transform by a fraction of a pixel for good, changing the
 * measured size, and so the pixel size, of every later export.
 */
export declare function withAuthoredStrokeWidths<T>(root: StyledElement, read: () => T): T;
export {};
//# sourceMappingURL=device-pixel-stroke.d.ts.map