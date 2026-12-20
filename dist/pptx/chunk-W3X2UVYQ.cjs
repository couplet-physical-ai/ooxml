'use strict';

// src/pptx/render/layout-gallery.ts
function scopeLayoutOptionsToSlide(options, activeLayoutPath) {
  if (!activeLayoutPath || !options.some((option) => option.masterPath)) {
    return options;
  }
  const activeMaster = options.find((option) => option.path === activeLayoutPath)?.masterPath;
  if (!activeMaster) {
    return options;
  }
  const scoped = options.filter((option) => option.masterPath === activeMaster);
  const chosenByName = /* @__PURE__ */ new Map();
  for (const option of scoped) {
    const isActive = option.path === activeLayoutPath;
    if (isActive || !chosenByName.has(option.name)) {
      chosenByName.set(option.name, option);
    }
  }
  const chosenPaths = new Set([...chosenByName.values()].map((option) => option.path));
  const emitted = /* @__PURE__ */ new Set();
  const result = [];
  for (const option of scoped) {
    if (!chosenPaths.has(option.path) || emitted.has(option.name)) {
      continue;
    }
    emitted.add(option.name);
    result.push(option);
  }
  return result;
}
function isCurrentLayout(option, activeLayoutPath) {
  return Boolean(activeLayoutPath) && option.path === activeLayoutPath;
}

exports.isCurrentLayout = isCurrentLayout;
exports.scopeLayoutOptionsToSlide = scopeLayoutOptionsToSlide;
