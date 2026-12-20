export { renderSvgPreview } from 'ooxml-core/drawingml';

// src/ribbon/svg-preview.ts
function safeColor(color, fallback = "none") {
  if (!color)
    return fallback;
  let c = color.trim();
  return /^#[0-9a-f]{3,8}$/iu.test(c) || /^rgba?\([\d\s.,%]+\)$/iu.test(c) || c === "none" ? c : c === "transparent" ? "none" : fallback;
}

export { safeColor };
