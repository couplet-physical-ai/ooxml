// src/visio/worker-scope.ts
var visioWorkerScope = typeof self < "u" && typeof self.postMessage == "function" && (typeof WorkerGlobalScope < "u" && self instanceof WorkerGlobalScope || "importScripts" in self) ? self : void 0;

export { visioWorkerScope };
