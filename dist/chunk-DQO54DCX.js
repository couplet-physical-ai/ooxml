// src/vba/host/bootstrap.ts
var VBA_SANDBOX_START = "ooxml-vba-start", VBA_SANDBOX_SCRIPT = `(() => {
	let started = false;
	addEventListener('message', (event) => {
		const data = event.data;
		const ports = event.ports;
		if (started || event.source !== parent || !data || data.type !== '${VBA_SANDBOX_START}') return;
		if (typeof data.source !== 'string' || ports.length !== 2) return;
		started = true;
		const control = ports[1];
		const fail = (message) => control.postMessage({ type: 'error', message: String(message || 'The macro Worker failed.') });
		try {
			const url = URL.createObjectURL(new Blob([data.source], { type: 'text/javascript' }));
			const worker = new Worker(url, { name: 'ooxml-vba-port' });
			worker.addEventListener('error', (error) => {
				error.preventDefault();
				fail(error.message);
			});
			worker.addEventListener('messageerror', () => fail('The macro Worker received a message it could not read.'));
			worker.postMessage({ type: 'ooxml-vba-port' }, [ports[0]]);
		} catch (error) {
			fail(error && error.message);
		}
	});
})();`, VBA_SANDBOX_SCRIPT_HASH = "'sha256-4NE2Xp5AFlVfPxutGjnGdydqXIT+cUOFIRX9hp8r0Ms='", VBA_SANDBOX_POLICY = [
  "default-src 'none'",
  `script-src ${VBA_SANDBOX_SCRIPT_HASH}`,
  "worker-src blob:",
  "connect-src 'none'",
  "img-src 'none'",
  "style-src 'none'",
  "font-src 'none'",
  "media-src 'none'",
  "object-src 'none'",
  "frame-src 'none'",
  "form-action 'none'",
  "base-uri 'none'"
].join("; ");
function vbaSandboxDocument() {
  return `<!doctype html><html><head><meta charset="utf-8"><meta http-equiv="Content-Security-Policy" content="${VBA_SANDBOX_POLICY}"></head><body><script>${VBA_SANDBOX_SCRIPT}<\/script></body></html>`;
}

// src/vba/host/sandbox.ts
async function workerSource(option) {
  if (typeof option == "string") return option;
  if (option) return option();
  let { VBA_WORKER_SOURCE } = await import('ooxml-core/vba/worker-source');
  if (!VBA_WORKER_SOURCE)
    throw new Error(
      "The macro Worker script is only in the built ooxml-core/vba/worker-source entry; pass workerSource when running from source."
    );
  return VBA_WORKER_SOURCE;
}
function loaded(frame, timeout) {
  return new Promise((resolve, reject) => {
    let timer = setTimeout(() => {
      frame.removeEventListener("load", done), reject(new Error("The macro sandbox did not load."));
    }, timeout), done = () => {
      clearTimeout(timer), resolve();
    };
    frame.addEventListener("load", done, { once: true });
  });
}
async function createVbaSandboxChannel(options = {}) {
  let source = await workerSource(options.workerSource), container = options.container ?? document.body, frame = container.ownerDocument.createElement("iframe");
  frame.setAttribute("sandbox", "allow-scripts"), frame.setAttribute("aria-hidden", "true"), frame.setAttribute("tabindex", "-1"), frame.setAttribute("title", "Macro sandbox"), frame.setAttribute("referrerpolicy", "no-referrer"), frame.style.cssText = "position:absolute;width:0;height:0;border:0;visibility:hidden", frame.srcdoc = vbaSandboxDocument();
  let ready = loaded(frame, options.loadTimeoutMillis ?? 1e4);
  container.append(frame);
  try {
    await ready;
  } catch (error) {
    throw frame.remove(), error;
  }
  let target = frame.contentWindow;
  if (!target)
    throw frame.remove(), new Error("The macro sandbox has no window.");
  let work = new MessageChannel(), control = new MessageChannel();
  target.postMessage({ type: VBA_SANDBOX_START, source }, "*", [work.port2, control.port2]);
  let stopped = false;
  return {
    postMessage(message) {
      stopped || work.port1.postMessage(message);
    },
    onMessage(listener) {
      let onWork = (event) => listener(event.data), onControl = (event) => {
        let data = event.data;
        if (data?.type !== "error") return;
        let message = typeof data.message == "string" ? data.message.slice(0, 1024) : "";
        listener({ type: "fault", message: message || "The macro Worker failed." });
      };
      return work.port1.addEventListener("message", onWork), control.port1.addEventListener("message", onControl), work.port1.start(), control.port1.start(), () => {
        work.port1.removeEventListener("message", onWork), control.port1.removeEventListener("message", onControl);
      };
    },
    terminate() {
      stopped || (stopped = true, work.port1.close(), control.port1.close(), frame.remove());
    }
  };
}

export { VBA_SANDBOX_POLICY, VBA_SANDBOX_SCRIPT, VBA_SANDBOX_SCRIPT_HASH, VBA_SANDBOX_START, createVbaSandboxChannel, vbaSandboxDocument };
