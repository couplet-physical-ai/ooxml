// src/ribbon/add-in-installations.ts
var installs = /* @__PURE__ */ new WeakMap(), INSTALLED_ADD_IN_LIMIT = 32;
function localAddIns(scope) {
  let installed = installs.get(scope) ?? /* @__PURE__ */ new Map();
  return installs.set(scope, installed), installed;
}

export { INSTALLED_ADD_IN_LIMIT, localAddIns };
