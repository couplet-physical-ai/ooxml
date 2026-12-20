import { containsComposed, modalActiveElement, modalFocusableElements } from './chunk-CNLG6MPB.js';

// src/region-focus.ts
var isClosed = (element) => !!element.hidden || element.inert || element.getAttribute("aria-hidden") === "true", ownerDocument = (scope) => scope.nodeType === 9 ? scope : scope.ownerDocument ?? document;
function regionEntryStop(region, entry) {
  let stops = modalFocusableElements(region), named = entry ? stops.find((stop2) => stop2.matches(entry)) : void 0, current = stops.find(
    (stop2) => stop2.getAttribute("aria-selected") === "true" || (stop2.getAttribute("aria-current") ?? "false") !== "false"
  ), stop = named ?? current ?? stops[0];
  return stop || (region.tabIndex = -1, region);
}
function moveRegionFocus(scope, regions, direction) {
  let open = regions.flatMap((region) => {
    let element = scope.querySelector(region.selector);
    return element ? [{ region, element }] : [];
  }).filter(({ element }) => !isClosed(element)), shown = open.filter(({ element }) => element.getClientRects().length > 0), list = shown.length > 0 ? shown : open;
  if (list.length === 0) return false;
  let doc = ownerDocument(scope), at = list.findIndex(({ element }) => containsComposed(element, modalActiveElement(doc))), from = at >= 0 ? at : direction > 0 ? -1 : list.length;
  for (let step = 1; step <= list.length; step += 1) {
    let next = list[(from + direction * step + list.length * 2) % list.length];
    if (next.region.focus?.(next.element) || (regionEntryStop(next.element, next.region.entry).focus({ preventScroll: true }), containsComposed(next.element, modalActiveElement(doc)))) return true;
  }
  return false;
}
function regionKeyDirection(event) {
  if (!(event.key !== "F6" || event.ctrlKey || event.metaKey || event.altKey || event.isComposing))
    return event.shiftKey ? -1 : 1;
}

export { moveRegionFocus, regionKeyDirection };
