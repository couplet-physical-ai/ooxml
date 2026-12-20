// src/menu/menu-model.ts
var EMPTY_MENU_STATE = { x: 0, y: 0, label: "", items: [] };
function nextEnabledIndex(items, from, step) {
  let count = items.length;
  for (let offset = 1; offset <= count; offset += 1) {
    let index = ((from + step * offset) % count + count) % count;
    if (!items[index]?.disabled) return index;
  }
  return -1;
}
function typeAheadIndex(items, from, query) {
  let needle = query.toLowerCase(), cycling = [...needle].every((char) => char === needle[0]), prefix = cycling ? needle[0] : needle;
  for (let offset = cycling ? 1 : 0; offset <= items.length; offset += 1) {
    let index = (from + offset + items.length) % items.length, item = items[index];
    if (item && !item.disabled && item.label.trim().toLowerCase().startsWith(prefix ?? ""))
      return index;
  }
  return -1;
}
function clampFlyoutPosition(input) {
  let margin = input.margin ?? 8, maxLeft = input.viewportWidth - input.width - margin, maxTop = input.viewportHeight - input.height - margin;
  return {
    left: Math.max(margin, input.width > 0 ? Math.min(input.x, maxLeft) : input.x),
    top: Math.max(margin, input.height > 0 ? Math.min(input.y, maxTop) : input.y)
  };
}

export { EMPTY_MENU_STATE, clampFlyoutPosition, nextEnabledIndex, typeAheadIndex };
