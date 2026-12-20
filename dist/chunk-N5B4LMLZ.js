// src/ribbon/add-in-runtime-settings.ts
var RUNTIME = /* @__PURE__ */ Symbol.for("office-ui.add-in-runtime"), ADD_IN_RUNTIME_CHANGED = "office-add-in-runtime-changed", ADD_IN_RUNTIME_REFRESHED = "office-add-in-runtime-refreshed";
function setOfficeAddInRuntime(host, runtime) {
  let target = host;
  target[RUNTIME] = runtime, target.dispatchEvent(new Event(ADD_IN_RUNTIME_CHANGED));
}
function addInRuntime(scopes) {
  for (let scope of scopes) {
    let settings = scope;
    if (settings[RUNTIME] !== void 0) return settings[RUNTIME];
  }
}
function allowedPaneUrl(source, runtime) {
  try {
    let url = new URL(source);
    if (url.protocol === "https:" && !url.username && !url.password && runtime?.frameSrcEnforced === !0 && runtime.origins.includes(url.origin))
      return url;
  } catch {
  }
}

export { ADD_IN_RUNTIME_CHANGED, ADD_IN_RUNTIME_REFRESHED, addInRuntime, allowedPaneUrl, setOfficeAddInRuntime };
