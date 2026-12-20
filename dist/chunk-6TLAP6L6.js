// src/xlsx/dialogs/provider-call.ts
async function callProvider(run, timeoutMs = 6e4) {
  let controller = new AbortController(), timer = setTimeout(() => controller.abort(), timeoutMs);
  try {
    return await Promise.race([
      run(controller.signal),
      new Promise(
        (_, reject) => controller.signal.addEventListener("abort", () => reject(new Error("Timed out")), {
          once: !0
        })
      )
    ]);
  } finally {
    clearTimeout(timer);
  }
}

export { callProvider };
