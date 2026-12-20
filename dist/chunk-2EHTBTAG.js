import { defineColorGrid } from './chunk-H3QEETLK.js';

// src/ink/register.ts
async function registerInkElements(registry) {
  let [{ defineInkPens }, { defineInkCanvas }] = await Promise.all([
    import('./ink-pens-N6GZFBEG.js'),
    import('./ink-canvas-YH6L7SLB.js')
  ]);
  defineColorGrid(registry), defineInkPens(registry), defineInkCanvas(registry);
}

export { registerInkElements };
