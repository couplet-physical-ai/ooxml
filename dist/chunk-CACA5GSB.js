// src/bindings/equality.ts
function shallowEqual(a, b) {
  if (a === b) return true;
  let left = { ...a }, right = { ...b }, keys = Object.keys(left);
  return keys.length === Object.keys(right).length && keys.every((key) => left[key] === right[key]);
}

export { shallowEqual };
