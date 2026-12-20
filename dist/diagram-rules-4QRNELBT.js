import { requestIsolated } from './chunk-4WOJ6OMI.js';

// src/visio/diagram-rules.ts
async function checkDrawingRules(source) {
  if (typeof Worker > "u") {
    let { checkVisioValidationRules } = await import('ooxml-core/visio');
    return checkVisioValidationRules(source);
  }
  let worker = new Worker(new URL("./rules-worker.js", import.meta.url), { type: "module" }), answer = await requestIsolated(worker, source, {
    timeout: "The check took too long and was stopped.",
    failed: "The rules could not be checked."
  });
  if (answer.type === "error") throw new Error(answer.message);
  return answer.results;
}

export { checkDrawingRules };
