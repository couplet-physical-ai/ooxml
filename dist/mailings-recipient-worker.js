import { readRecipientFile } from './chunk-GGAGT6JR.js';

// src/docx/mailings/mailings-recipient-worker.ts
self.addEventListener(
  "message",
  (event) => {
    if (event.origin && event.origin !== self.location.origin) return;
    let { file, delimiter } = event.data;
    readRecipientFile(file, delimiter).then(
      (data) => self.postMessage(data),
      () => self.postMessage(null)
    );
  },
  { once: true }
);
