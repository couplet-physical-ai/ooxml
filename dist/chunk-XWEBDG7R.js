// src/ribbon/add-in-preferences.ts
var ADD_IN_PREFERENCES_CHANGED = "office-add-in-preferences-changed", PREFERENCES = /* @__PURE__ */ Symbol.for("office-ui.add-in-preferences");
function setOfficeAddInPreferences(host, preferences) {
  host[PREFERENCES] !== preferences && (host[PREFERENCES] = preferences, host.dispatchEvent(new Event(ADD_IN_PREFERENCES_CHANGED)));
}
function addInPreferences(scopes) {
  for (let scope of scopes) if (scope[PREFERENCES] !== void 0) return scope[PREFERENCES];
}

export { ADD_IN_PREFERENCES_CHANGED, addInPreferences, setOfficeAddInPreferences };
