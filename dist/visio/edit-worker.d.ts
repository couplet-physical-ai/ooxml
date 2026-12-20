import type { EditWorkerAdvances, EditWorkerRequest } from './worker-editor.js';
export declare function createEditWorkerHandler(worker: DedicatedWorkerGlobalScope): (data: EditWorkerRequest | EditWorkerAdvances) => Promise<void>;
