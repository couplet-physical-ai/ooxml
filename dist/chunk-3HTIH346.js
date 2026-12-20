import { loadEquationTools } from 'ooxml-core/math';

// src/docx/equation-kit.ts
var loaded, loading;
function loadEquationKit() {
  return loading ??= loadEquationTools().then((tools) => loaded = tools), loading;
}
function equationKit() {
  if (!loaded) throw new Error("The equation tools are not loaded yet.");
  return loaded;
}

export { equationKit, loadEquationKit };
