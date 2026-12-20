/** A gradient stop on the 0-100 position scale. */
export interface SvgImageGradientStop {
    color: string;
    position: number;
    opacity?: number;
}
/**
 * A linear gradient in `objectBoundingBox` space: the angle is measured in the
 * unit square and stretched to the box, with the first and last stops on the
 * box corners the angle reaches (`|cos| + |sin|` span), as PowerPoint draws a
 * `scaled="1"` gradient.
 */
export declare function buildScaledLinearGradientImage(stops: readonly SvgImageGradientStop[], ooxmlAngleDegrees: number): string;
/**
 * A `path="circle"` gradient whose focus (`fx`, `fy`, fractions of the box) is
 * off-centre: a true circle (in the box's own pixels, so `width` and `height`
 * are needed) circumscribing the box, with the focus as SVG's focal point.
 */
export declare function buildFocalCircleGradientImage(stops: readonly SvgImageGradientStop[], fx: number, fy: number, width: number, height: number): string;
/** The markup behind {@link buildFocalCircleGradientImage}, without the CSS `url()` wrapper. */
export declare function buildFocalCircleGradientSvg(stops: readonly SvgImageGradientStop[], fx: number, fy: number, width: number, height: number): string;
/**
 * A linear gradient whose angle is a true angle on the box (`scaled="0"`):
 * the line runs through the centre at `ooxmlAngleDegrees` in the box's own
 * pixels and spans the box's projection onto it, so its iso-lines stay
 * perpendicular to the angle however wide the box is.
 */
export declare function buildTrueAngleLinearGradientSvg(stops: readonly SvgImageGradientStop[], ooxmlAngleDegrees: number, width: number, height: number): string;
//# sourceMappingURL=gradient-svg-image.d.ts.map