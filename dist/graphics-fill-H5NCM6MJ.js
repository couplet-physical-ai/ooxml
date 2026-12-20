import { createInsertDialogFrame } from './chunk-ZO4V4SWP.js';
import './chunk-4INH5I6K.js';
import './chunk-DHWAV7LQ.js';
import './chunk-CNLG6MPB.js';
import './chunk-LC3J4FK3.js';
import './chunk-5M7LW5LN.js';
import './chunk-BLDJNF5J.js';
import './chunk-RC3W3CDI.js';
import './chunk-O2P4IQXC.js';

// src/form/graphics-fill.ts
function pickGraphicsFill(host, effects, labels) {
  let doc = host.ownerDocument, body = doc.createElement("div"), label = doc.createElement("label"), color = doc.createElement("input");
  color.type = "color";
  let fill = effects?.find((effect) => effect.kind === "standard" && effect.name === "clrRepl"), current = fill?.kind === "standard" ? fill.colors?.[0] : void 0;
  current?.kind === "srgb" && /^[0-9a-f]{6}$/i.test(current.value) && (color.value = "#" + current.value), label.append(labels.color, " ", color);
  let reset = doc.createElement("button");
  return reset.type = "button", reset.textContent = labels.reset, reset.disabled = !fill, reset.style.marginInlineStart = "12px", body.append(label, reset), new Promise((resolve) => {
    let frame = createInsertDialogFrame(
      host,
      body,
      () => {
        resolve({
          standard: {
            name: "clrRepl",
            colors: [{ kind: "srgb", value: color.value.slice(1), transforms: [] }]
          }
        }), frame.dialog.close();
      },
      () => {
        resolve(void 0), frame.dialog.remove();
      }
    );
    reset.addEventListener("click", () => {
      resolve({ removeStandard: "clrRepl" }), frame.dialog.close();
    }), frame.sync(labels.heading, labels.close, labels.cancel, labels.apply, true), frame.dialog.show();
  });
}

export { pickGraphicsFill };
