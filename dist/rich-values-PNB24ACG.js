import { textArea, field, text } from './chunk-WF4LZ3FD.js';
import { showDialog } from './chunk-HTFW6GJW.js';
import './chunk-U4YVPWTS.js';
import './chunk-TETCYCAV.js';
import './chunk-DHWAV7LQ.js';
import './chunk-CNLG6MPB.js';
import './chunk-LC3J4FK3.js';
import './chunk-5M7LW5LN.js';
import './chunk-BLDJNF5J.js';
import './chunk-RC3W3CDI.js';
import './chunk-O2P4IQXC.js';
import { target, sheetLocked } from 'ooxml-core/xlsx/ui';

async function editPictureAltText(ctx, current, initial) {
  let input = textArea(ctx, initial, 4);
  input.maxLength = 1024;
  let alt = await showDialog(ctx, {
    name: "in-cell-alt-text",
    heading: "Alt Text",
    body: field(ctx, "Alt Text", input),
    submit: () => input.value
  });
  alt !== void 0 && !ctx.readOnly() && target(ctx)?.ws === current.ws && !sheetLocked(ctx) && current.session.setCellPictureAltText(current.sheet, current.active, alt);
}
async function showLinkedData(ctx, card) {
  let doc = ctx.host.ownerDocument, fields = doc.createElement("dl");
  for (let { name: name2, value } of card.fields) {
    let label = doc.createElement("dt");
    label.textContent = name2;
    let detail = doc.createElement("dd");
    detail.textContent = value, fields.append(label, detail);
  }
  let name = doc.createElement("strong");
  name.textContent = card.text, await showDialog(ctx, {
    name: "linked-data-card",
    heading: "Linked Data Type",
    body: [
      name,
      fields,
      text(ctx, "Refresh is unavailable. This workbook shows cached linked data.")
    ],
    okLabel: null
  });
}

export { editPictureAltText, showLinkedData };
