// src/bindings/lifecycle.ts
var LIFECYCLE_SLOTS = [
  "onReady",
  "onLoad",
  "onError",
  "onDirtyChange",
  "onModeChange",
  "onZoomChange",
  "onSelectionChange"
];
function lifecycleRules(contract) {
  return lifecycleOptionNames(contract).flatMap((slot) => {
    let entry = contract.lifecycle[slot];
    return entry === "mount" ? [] : [[slot, typeof entry == "string" ? { event: entry } : entry]];
  });
}
function lifecycleOptionNames(contract) {
  let lifecycle = contract.lifecycle;
  if (!lifecycle) return [];
  let delivered = new Set(Object.values(contract.events).map((rule) => rule.option));
  return LIFECYCLE_SLOTS.filter((slot) => lifecycle[slot] !== void 0 && !delivered.has(slot));
}
var lifecycleEmitName = (slot) => slot.charAt(2).toLowerCase() + slot.slice(3);

// src/bindings/props.ts
function propKeys(contract) {
  return Object.keys(contract.props);
}
function pickProps(contract, source, definedOnly = false) {
  let from = source, picked = {};
  for (let key of propKeys(contract)) {
    let value = from[key];
    (!definedOnly || value !== void 0) && (picked[key] = value);
  }
  return picked;
}

export { LIFECYCLE_SLOTS, lifecycleEmitName, lifecycleOptionNames, lifecycleRules, pickProps, propKeys };
