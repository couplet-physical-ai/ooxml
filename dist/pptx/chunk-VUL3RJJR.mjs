import { OFFICE_STANDARD_COLORS } from 'ooxml-core/color';
import { translateOr } from 'ooxml-core/i18n';

// src/form/color-swatches.ts
function swatchId(label) {
  const words = label.split(/\s+/u);
  return words.map(
    (word, index) => index === 0 ? word.toLowerCase() : word.charAt(0).toUpperCase() + word.slice(1).toLowerCase()
  ).join("");
}
var OFFICE_COLOR_SWATCHES = OFFICE_STANDARD_COLORS.map(
  (swatch) => {
    const id = swatchId(swatch.label);
    return {
      hex: swatch.hex,
      label: swatch.label,
      labelKey: `pptx.colorPicker.officeStandard.${id}`,
      id
    };
  }
);
var OFFICE_COLOR_SWATCH_HEXES = OFFICE_COLOR_SWATCHES.map(
  (swatch) => swatch.hex
);
function officeColorSwatchLabel(swatch, translate) {
  return translateOr(translate, swatch.labelKey, swatch.label);
}

export { OFFICE_COLOR_SWATCHES, OFFICE_COLOR_SWATCH_HEXES, officeColorSwatchLabel };
