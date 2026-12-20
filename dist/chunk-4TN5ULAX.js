import { chartQuickLayoutItemNumber, chartStyleGallerySection, chartColorGallerySections, chartQuickLayoutGallerySection } from './chunk-7WDGZQAW.js';
import { normalizeEditorLocale, translate, translateTemplate } from './chunk-Z7YCQDRB.js';
import { docxChartDesign, docxChartColorScheme } from 'ooxml-core/docx';

var LABELS = {
  styles: "Chart Styles",
  colors: "Change Colors",
  layouts: "Quick Layout"
};
function chartDesignPick(kind, item) {
  if (kind === "styles") return { kind: "stylePreset", preset: item };
  if (kind === "colors") {
    let palette = Number(item);
    return Number.isInteger(palette) ? { kind: "colorPalette", palette } : void 0;
  }
  let layout = chartQuickLayoutItemNumber(item);
  return layout === void 0 ? void 0 : { kind: "quickLayout", layout };
}
function translated(locale, section) {
  return {
    ...section.title ? { title: translate(locale, section.title) } : {},
    columns: section.columns,
    tileWidth: section.tileWidth,
    tileHeight: section.tileHeight,
    items: section.items.map((item) => ({
      id: item.id,
      label: translateTemplate(
        locale,
        item.labelTemplate,
        item.labelParams ?? {}
      ),
      preview: item.previewSvg,
      applied: item.applied
    }))
  };
}
function sectionsOf(kind, chart, theme) {
  let design = docxChartDesign(chart);
  return kind === "styles" ? { sections: [chartStyleGallerySection(design?.stylePreset)], available: !!design } : kind === "colors" ? {
    sections: chartColorGallerySections(docxChartColorScheme(theme), design?.colorPalette),
    available: !!design
  } : {
    sections: [chartQuickLayoutGallerySection(design?.quickLayout)],
    available: !!design?.takesQuickLayout
  };
}
var drawn = /* @__PURE__ */ new WeakMap();
function syncChartDesignGalleries(panel, chart, active, theme) {
  let locale = normalizeEditorLocale(
    panel.closest("[data-editor-locale]")?.dataset.editorLocale
  );
  for (let gallery of panel.querySelectorAll("[data-chart-gallery]")) {
    let kind = gallery.dataset.chartGallery, { sections, available } = sectionsOf(kind, chart, theme), disabled = !active || !available, key = JSON.stringify([
      locale,
      disabled,
      sections.map((s) => s.items.map((i) => [i.id, i.applied, i.previewSvg.length]))
    ]);
    if (drawn.get(gallery) === key) continue;
    drawn.set(gallery, key);
    let label = translate(locale, LABELS[kind]);
    gallery.state = {
      id: `chart-${kind}`,
      label,
      moreLabel: label,
      disabled,
      sections: sections.map((section) => translated(locale, section))
    };
  }
}

export { chartDesignPick, syncChartDesignGalleries };
