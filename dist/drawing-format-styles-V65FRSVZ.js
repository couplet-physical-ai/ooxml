import { pictureStyleTileSvg } from './chunk-XHJJUU4V.js';
import './chunk-TTNA77S6.js';
import { PICTURE_STYLES, WORD_ART_STYLES, SHAPE_STYLE_COLUMNS, themeShapeStyle, presetShapeStyle, SHAPE_THEME_STYLE_ROWS, SHAPE_PRESET_STYLE_ROWS } from 'ooxml-core/drawingml';
import { shapeSvg } from 'ooxml-core/xlsx';

var svg = '<svg xmlns="http://www.w3.org/2000/svg"';
function shapeStyleTiles(workbook, translate) {
  let tiles = (block, rows, section) => rows.flatMap(
    ({ label }, row) => SHAPE_STYLE_COLUMNS.map((column, index) => {
      let id = `${block}-${row}-${index}`, style = block === "theme" ? { style: themeShapeStyle(row, column) } : presetShapeStyle(row, column), preview = shapeSvg(
        {
          kind: "shape",
          geometry: "rect",
          frame: { x: 0, y: 0, width: 0, height: 0 },
          ...style
        },
        44,
        26,
        { theme: workbook?.theme, idPrefix: `xlsx-style-${id}-` }
      ), color = index === 0 ? translate("Dark 1") : translate("Accent {n}", { n: index });
      return { id, section, label: `${translate(label)} - ${color}`, preview };
    })
  );
  return [
    ...tiles("theme", SHAPE_THEME_STYLE_ROWS, "Theme Styles"),
    ...tiles("preset", SHAPE_PRESET_STYLE_ROWS, "Presets")
  ];
}
var pictureStyleTiles = PICTURE_STYLES.map((spec) => ({
  id: spec.key,
  label: spec.label,
  preview: pictureStyleTileSvg(spec)
})), wordArtStyleTiles = (translate) => WORD_ART_STYLES.map(({ fill, outline, shadow }, index) => ({
  id: String(index),
  label: translate("WordArt style {n}", { n: index + 1 }),
  preview: `${svg} width="52" height="30" viewBox="0 0 52 30">${shadow ? `<text x="27" y="24" text-anchor="middle" font-size="20" font-weight="bold" fill="#${shadow}">Ab</text>` : ""}<text x="25" y="22" text-anchor="middle" font-size="20" font-weight="bold" fill="#${fill}" stroke="${outline ? "#" + outline : "none"}" paint-order="stroke">Ab</text></svg>`
}));

export { pictureStyleTiles, shapeStyleTiles, wordArtStyleTiles };
