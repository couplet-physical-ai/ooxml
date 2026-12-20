'use strict';

// src/ribbon/add-in-runtime-settings.ts
var RUNTIME = /* @__PURE__ */ Symbol.for("office-ui.add-in-runtime");
var ADD_IN_RUNTIME_CHANGED = "office-add-in-runtime-changed";
var ADD_IN_RUNTIME_REFRESHED = "office-add-in-runtime-refreshed";
function addInRuntime(scopes) {
  for (const scope of scopes) {
    const settings = scope;
    if (settings[RUNTIME] !== void 0) return settings[RUNTIME];
  }
}
function allowedPaneUrl(source, runtime) {
  try {
    const url = new URL(source);
    if (url.protocol === "https:" && !url.username && !url.password && runtime?.frameSrcEnforced === true && runtime.origins.includes(url.origin))
      return url;
  } catch {
  }
}

exports.ADD_IN_RUNTIME_CHANGED = ADD_IN_RUNTIME_CHANGED;
exports.ADD_IN_RUNTIME_REFRESHED = ADD_IN_RUNTIME_REFRESHED;
exports.addInRuntime = addInRuntime;
exports.allowedPaneUrl = allowedPaneUrl;
