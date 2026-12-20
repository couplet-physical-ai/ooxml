import { safeColor, renderSvgPreview } from './chunk-TTNA77S6.js';
import { CHART_STYLE_PRESETS, CHART_COLOR_PALETTES, CHART_QUICK_LAYOUTS, chartPaletteColors } from 'ooxml-core/chart';

// src/ribbon/color-preview.ts
var num = (value) => String(Math.round(value * 100) / 100);
function swatchStripSvg(colors, size) {
  let w = size.width / Math.max(colors.length, 1), body = colors.map(
    (color, i) => `<rect x="${num(i * w)}" y="0" width="${num(w)}" height="${size.height}" fill="${safeColor(color, "#808080")}"/>`
  ).join("");
  return renderSvgPreview(size.width, size.height, "", body);
}

// src/chart/gallery-tiles.ts
function num2(value) {
  return String(Math.round(value * 100) / 100);
}
var HEIGHTS = [0.55, 0.8, 0.4, 0.95, 0.7, 0.5];
function columnChartTileSvg(colors, size) {
  let series = colors.slice(0, 4), pad = 4, plotW = size.width - pad * 2, plotH = size.height - pad * 2, groupW = plotW / 3, barW = groupW * 0.8 / Math.max(series.length, 1), bars = [];
  for (let g = 0; g < 3; g++)
    series.forEach((color, s) => {
      let h = plotH * (HEIGHTS[(g + s * 2) % HEIGHTS.length] ?? 0.5), x = pad + g * groupW + groupW * 0.1 + s * barW;
      bars.push(
        `<rect x="${num2(x)}" y="${num2(pad + plotH - h)}" width="${num2(barW * 0.9)}" height="${num2(h)}" fill="${safeColor(color, "#808080")}"/>`
      );
    });
  let axis = `<line x1="${pad}" y1="${num2(pad + plotH)}" x2="${num2(pad + plotW)}" y2="${num2(pad + plotH)}" stroke="#A6A6A6" stroke-width="0.75"/>`, bg = `<rect x="0" y="0" width="${size.width}" height="${size.height}" fill="#FFFFFF"/>`;
  return renderSvgPreview(size.width, size.height, "", bg + bars.join("") + axis);
}
var INK = "#7F7F7F", ACCENT = "#4472C4";
function chartLayoutTileSvg(sketch, size) {
  let parts = [
    `<rect x="0" y="0" width="${size.width}" height="${size.height}" fill="#FFFFFF"/>`
  ], top = 3, bottom = size.height - 3, left = 3, right = size.width - 3, bar = (x, y, w2, h, color = INK) => parts.push(
    `<rect x="${num2(x)}" y="${num2(y)}" width="${num2(w2)}" height="${num2(h)}" fill="${color}"/>`
  );
  if (sketch.title && (bar(size.width * 0.3, top, size.width * 0.4, 3), top += 6), sketch.legend === "t" ? (bar(size.width * 0.35, top, size.width * 0.3, 2, ACCENT), top += 5) : sketch.legend === "b" && !sketch.dataTable ? (bar(size.width * 0.35, bottom - 2, size.width * 0.3, 2, ACCENT), bottom -= 5) : sketch.legend === "r" ? (bar(right - 6, (top + bottom) / 2 - 5, 6, 10, ACCENT), right -= 9) : sketch.legend === "l" && (bar(left, (top + bottom) / 2 - 5, 6, 10, ACCENT), left += 9), sketch.dataTable) {
    for (let r = 0; r < 3; r++)
      parts.push(
        `<rect x="${num2(left + 4)}" y="${num2(bottom - (3 - r) * 3)}" width="${num2(right - left - 4)}" height="3" fill="none" stroke="${INK}" stroke-width="0.5"/>`
      );
    bottom -= 11;
  }
  sketch.catAxisTitle && (bar((left + right) / 2 - 6, bottom - 2, 12, 2), bottom -= 4), sketch.valAxisTitle && (bar(left, (top + bottom) / 2 - 6, 2, 12), left += 4), sketch.valueAxis && (left += 3);
  let plotH = bottom - top;
  if (sketch.majorGridlines || sketch.minorGridlines) {
    let lines = sketch.minorGridlines ? 6 : 3;
    for (let i = 0; i < lines; i++) {
      let y = top + plotH * i / lines;
      parts.push(
        `<line x1="${num2(left)}" y1="${num2(y)}" x2="${num2(right)}" y2="${num2(y)}" stroke="#D9D9D9" stroke-width="${sketch.minorGridlines && i % 2 ? "0.4" : "0.7"}"/>`
      );
    }
  }
  let heights = [0.5, 0.8, 0.65], w = (right - left) / 7;
  return heights.forEach((h, i) => {
    let x = left + w * (1 + i * 2);
    bar(x, bottom - plotH * h, w, plotH * h, ACCENT), sketch.dataLabels && bar(x + w * 0.2, bottom - plotH * h - 2.5, w * 0.6, 1.5);
  }), parts.push(
    `<line x1="${num2(left)}" y1="${num2(bottom)}" x2="${num2(right)}" y2="${num2(bottom)}" stroke="${INK}" stroke-width="0.6"/>`
  ), renderSvgPreview(size.width, size.height, "", parts.join(""));
}

// src/chart/design-galleries.ts
var CHART_STYLE_TILE = { width: 60, height: 44 }, CHART_COLOR_TILE = { width: 96, height: 14 }, CHART_LAYOUT_TILE = { width: 56, height: 44 };
function chartStyleGallerySection(appliedId) {
  return {
    id: "styles",
    columns: 6,
    tileWidth: CHART_STYLE_TILE.width,
    tileHeight: CHART_STYLE_TILE.height,
    items: CHART_STYLE_PRESETS.map((preset) => ({
      id: preset.id,
      label: preset.label,
      labelTemplate: preset.label,
      previewSvg: columnChartTileSvg(preset.colors(), CHART_STYLE_TILE),
      applied: preset.id === appliedId
    }))
  };
}
var COLOR_GROUPS = [
  ["colorful", "Colorful", "Colorful Palette {n}"],
  ["monochromatic", "Monochromatic", "Monochromatic Palette {n}"]
];
function colorItem(palette, scheme, template, appliedId) {
  let count = palette.group === "colorful" ? Math.max(palette.base.length, 6) : 6;
  return {
    id: String(palette.id),
    label: template.replace("{n}", String(palette.index)),
    labelTemplate: template,
    labelParams: { n: palette.index },
    previewSvg: swatchStripSvg(chartPaletteColors(palette, count, scheme), CHART_COLOR_TILE),
    applied: palette.id === appliedId
  };
}
function chartColorGallerySections(scheme, appliedId) {
  return COLOR_GROUPS.map(([group, title, template]) => ({
    id: group,
    title,
    columns: 1,
    tileWidth: CHART_COLOR_TILE.width,
    tileHeight: CHART_COLOR_TILE.height,
    items: CHART_COLOR_PALETTES.filter((palette) => palette.group === group).map(
      (palette) => colorItem(palette, scheme, template, appliedId)
    )
  }));
}
function chartQuickLayoutGallerySection(appliedN) {
  return {
    id: "layouts",
    columns: 4,
    tileWidth: CHART_LAYOUT_TILE.width,
    tileHeight: CHART_LAYOUT_TILE.height,
    items: CHART_QUICK_LAYOUTS.map((layout) => ({
      id: `layout${layout.n}`,
      label: `Layout ${layout.n}`,
      labelTemplate: "Layout {n}",
      labelParams: { n: layout.n },
      previewSvg: chartLayoutTileSvg(layout, CHART_LAYOUT_TILE),
      applied: layout.n === appliedN
    }))
  };
}
function chartQuickLayoutItemNumber(id) {
  let match = /^layout(\d+)$/u.exec(id), n = match ? Number(match[1]) : NaN;
  return CHART_QUICK_LAYOUTS.some((layout) => layout.n === n) ? n : void 0;
}

export { chartColorGallerySections, chartQuickLayoutGallerySection, chartQuickLayoutItemNumber, chartStyleGallerySection };
