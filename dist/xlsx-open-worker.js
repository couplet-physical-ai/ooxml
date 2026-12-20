import { calculateOnOpenCells } from 'ooxml-core/xlsx';
import { loadWorkbook } from 'ooxml-core/xlsx/load';

// src/xlsx/xlsx-open-worker.ts
var worker = self, reply = (message, transfer = []) => worker.postMessage(message, transfer);
worker.onmessage = async (event) => {
  if (event.origin && event.origin !== self.location.origin) return;
  let { bytes, timeLimitMs, ...options } = event.data;
  try {
    let workbook = await loadWorkbook(bytes, options);
    reply({ kind: "read" });
    let { calculation, cells } = calculateOnOpenCells(workbook, { timeLimitMs });
    if (calculation.stopped) return reply({ kind: "stopped", reason: calculation.stopped });
    if (!cells) return reply({ kind: "skipped" });
    reply(
      { kind: "done", cells },
      cells.sheets.flatMap((sheet) => [
        sheet.cells.buffer,
        sheet.anchors.buffer,
        sheet.released.buffer
      ])
    );
  } catch (cause) {
    reply({ kind: "error", message: cause instanceof Error ? cause.message : String(cause) });
  }
};
reply({ kind: "ready" });
