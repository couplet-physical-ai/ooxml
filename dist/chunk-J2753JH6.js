import { loadInkTools } from 'ooxml-core/drawingml';

// src/ink/tools.ts
var loaded;
async function loadTools() {
  return loaded ??= await loadInkTools();
}
function inkTools() {
  if (!loaded) throw new Error("The ink tools are not loaded yet.");
  return loaded;
}

export { inkTools, loadTools };
