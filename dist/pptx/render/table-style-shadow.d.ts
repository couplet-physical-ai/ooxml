/**
 * The drop shadow a table style draws under the whole table.
 *
 * "Themed Style 1" and "Themed Style 2" reference a theme effect style from
 * `a:tblBg/a:effectRef` (the third one is an outer shadow in every Office
 * theme); PowerPoint paints it on the table's outline, which no cell can show,
 * so it belongs on the `<table>` element (see `tableContainerCss`). The
 * shadow takes the same blur profile as a shape's outer shadow
 * (`effect-profile.ts`).
 *
 * @module render/table-style-shadow
 */
import type { ParsedTableStyleEntry } from 'ooxml-core/pptx';
/**
 * The CSS `box-shadow` of the table style's background effect, or `undefined`
 * when the style has none (or `entry` has not had its theme references
 * resolved, see `resolveTableStyleThemeRefs`).
 */
export declare function tableStyleShadowCss(entry: ParsedTableStyleEntry | undefined): string | undefined;
//# sourceMappingURL=table-style-shadow.d.ts.map