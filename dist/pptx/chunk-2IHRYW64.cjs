'use strict';

// src/ribbon/add-in-installations.ts
var installs = /* @__PURE__ */ new WeakMap();
var INSTALLED_ADD_IN_LIMIT = 32;
function localAddIns(scope) {
  const installed = installs.get(scope) ?? /* @__PURE__ */ new Map();
  installs.set(scope, installed);
  return installed;
}

// src/ribbon/add-in-preferences.ts
var ADD_IN_PREFERENCES_CHANGED = "office-add-in-preferences-changed";
var PREFERENCES = /* @__PURE__ */ Symbol.for("office-ui.add-in-preferences");
function addInPreferences(scopes) {
  for (const scope of scopes) if (scope[PREFERENCES] !== void 0) return scope[PREFERENCES];
}

exports.ADD_IN_PREFERENCES_CHANGED = ADD_IN_PREFERENCES_CHANGED;
exports.INSTALLED_ADD_IN_LIMIT = INSTALLED_ADD_IN_LIMIT;
exports.addInPreferences = addInPreferences;
exports.localAddIns = localAddIns;
