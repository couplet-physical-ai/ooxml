// src/ribbon/add-in-requirements.ts
var selectionSets = /* @__PURE__ */ new Map([
  ["selection", "1.1"],
  ["textcoercion", "1.1"]
]);
function isSelectionSet(name) {
  return selectionSets.has(name.toLowerCase());
}
function addInCapabilities(hasSelection) {
  return hasSelection ? { sets: selectionSets } : {};
}
function isAddInSetSupported(hasSelection, name, minVersion = "1.1") {
  if (!hasSelection || typeof name != "string" || typeof minVersion != "string" || !isSelectionSet(name) || !/^\d{1,5}(?:\.\d{1,5}){0,3}$/.test(minVersion)) return false;
  let [major = 0, minor = 0, ...rest] = minVersion.split(".").map(Number);
  return major < 1 || major === 1 && (minor < 1 || minor === 1 && rest.every((part) => part === 0));
}

// src/ribbon/add-in-settings.ts
var CATALOG = /* @__PURE__ */ Symbol.for("office-ui.add-in-catalog"), STOREFRONT = /* @__PURE__ */ Symbol.for("office-ui.add-in-storefront"), RESOLVER = /* @__PURE__ */ Symbol.for("office-ui.add-in-marketplace-resolver"), ENTRY_LIMIT = 128;
function setOfficeAddInCatalog(host, entries) {
  let target = host;
  entries.length ? target[CATALOG] = entries.slice(0, ENTRY_LIMIT) : delete target[CATALOG];
}
function setOfficeAddInStorefront(host, storefront) {
  let target = host;
  target[STOREFRONT] = storefront !== "off" && storefront.kind === "catalog" ? { kind: "catalog", entries: storefront.entries.slice(0, ENTRY_LIMIT) } : storefront;
}
function setOfficeAddInMarketplaceResolver(host, resolver) {
  let target = host;
  target[RESOLVER] = resolver;
}
function addInSettings(scopes) {
  let catalog, storefront, resolver;
  for (let current of scopes) {
    let settings = current;
    catalog ??= settings[CATALOG], storefront ??= settings[STOREFRONT], resolver === void 0 && (resolver = settings[RESOLVER]);
  }
  return { catalog: catalog ?? [], storefront: storefront ?? "off", resolver };
}

export { addInCapabilities, addInSettings, isAddInSetSupported, isSelectionSet, setOfficeAddInCatalog, setOfficeAddInMarketplaceResolver, setOfficeAddInStorefront };
