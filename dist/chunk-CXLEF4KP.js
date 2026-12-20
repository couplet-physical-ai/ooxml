import { createCanvasMeasurer } from './chunk-SJPO6FLV.js';

// src/docx/pdf/export-pdf-entry.ts
async function exportDocxPdf(model, options = {}) {
  let { exportDocxPdf: run } = await import('./export-pdf-load-JXEUR4UJ.js');
  return options.measurer || typeof document > "u" ? run(model, options) : run(model, { ...options, measurer: createCanvasMeasurer() });
}

export { exportDocxPdf };
