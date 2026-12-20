/**
 * The sandbox frame's document and its one script. The script waits for the page's start message
 * (from the parent window only), makes the macro Worker from the script text it carries (a
 * `blob:` URL, the only thing the frame may load) and hands the Worker the page's port; Worker
 * failures go back over the control port. The frame has an opaque origin (`sandbox="allow-scripts"`
 * without `allow-same-origin`): it can reach neither the page's DOM nor its storage, and its own
 * policy refuses every request (`connect-src 'none'`).
 *
 * A page whose Content Security Policy limits scripts must allow this script by its hash,
 * `VBA_SANDBOX_SCRIPT_HASH`: a srcdoc frame inherits the page's policy. A test keeps the hash
 * equal to the script's.
 */
/** The start message the page posts to the frame, with the Worker's port and the control port. */
export declare const VBA_SANDBOX_START = "ooxml-vba-start";
/** The bootstrap script, byte for byte as the hash covers it. */
export declare const VBA_SANDBOX_SCRIPT = "(() => {\n\tlet started = false;\n\taddEventListener('message', (event) => {\n\t\tconst data = event.data;\n\t\tconst ports = event.ports;\n\t\tif (started || event.source !== parent || !data || data.type !== 'ooxml-vba-start') return;\n\t\tif (typeof data.source !== 'string' || ports.length !== 2) return;\n\t\tstarted = true;\n\t\tconst control = ports[1];\n\t\tconst fail = (message) => control.postMessage({ type: 'error', message: String(message || 'The macro Worker failed.') });\n\t\ttry {\n\t\t\tconst url = URL.createObjectURL(new Blob([data.source], { type: 'text/javascript' }));\n\t\t\tconst worker = new Worker(url, { name: 'ooxml-vba-port' });\n\t\t\tworker.addEventListener('error', (error) => {\n\t\t\t\terror.preventDefault();\n\t\t\t\tfail(error.message);\n\t\t\t});\n\t\t\tworker.addEventListener('messageerror', () => fail('The macro Worker received a message it could not read.'));\n\t\t\tworker.postMessage({ type: 'ooxml-vba-port' }, [ports[0]]);\n\t\t} catch (error) {\n\t\t\tfail(error && error.message);\n\t\t}\n\t});\n})();";
/** `'sha256-...'` of `VBA_SANDBOX_SCRIPT`, for a page's `script-src`. */
export declare const VBA_SANDBOX_SCRIPT_HASH = "'sha256-4NE2Xp5AFlVfPxutGjnGdydqXIT+cUOFIRX9hp8r0Ms='";
/** The policy of the frame itself: the bootstrap script, a `blob:` Worker, nothing else. */
export declare const VBA_SANDBOX_POLICY: string;
/** The frame's `srcdoc`. */
export declare function vbaSandboxDocument(): string;
