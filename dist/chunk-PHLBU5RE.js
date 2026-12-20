import { translate } from './chunk-Z7YCQDRB.js';
import { Plugin } from 'prosemirror-state';
import { Decoration, DecorationSet } from 'prosemirror-view';
import { sectionsOf } from 'ooxml-core/docx';
export { sectionsOf, setColumns, setLineNumbering, setMargins, setOrientation, setPageNumbering, setTitlePage, setVerticalAlign, withSection } from 'ooxml-core/docx';
import { expectDefined } from 'ooxml-core/docx/ui';

function selectedBlockIndex(view) {
  return view.state.selection.$from.index(0);
}
function currentSectionIndex(view, model) {
  let sections = sectionsOf(model), block = selectedBlockIndex(view);
  for (let [index, section] of sections.slice(0, -1).entries())
    if (model.blocks.findIndex((item) => item.id === section.endsAtBlockId) >= block) return index;
  return sections.length - 1;
}
function insertSectionBreak(view, model, type) {
  let block = model.blocks[selectedBlockIndex(view)];
  if (!block || block.type !== "paragraph")
    throw new Error("Place the cursor in a paragraph to insert a section break.");
  if (block.id === model.blocks.at(-1)?.id)
    throw new Error("A section break needs text after it; add a paragraph below first.");
  let sections = sectionsOf(model);
  if (sections.some((section) => section.endsAtBlockId === block.id)) return model;
  let index = currentSectionIndex(view, model), current = expectDefined(sections[index], "current section"), next = [...sections];
  return next.splice(
    index,
    1,
    { ...structuredClone(current), endsAtBlockId: block.id },
    { ...current, type }
  ), { ...model, sections: next };
}
var BREAK_LABEL = {
  nextPage: "Section Break (Next Page)",
  continuous: "Section Break (Continuous)",
  evenPage: "Section Break (Even Page)",
  oddPage: "Section Break (Odd Page)",
  nextColumn: "Section Break (Next Column)"
};
function sectionBreaksPlugin(locale) {
  return new Plugin({
    props: {
      decorations(state) {
        let json = state.doc.attrs.sections, sections = typeof json == "string" ? JSON.parse(json) : [];
        if (sections.length < 2) return null;
        let labels = /* @__PURE__ */ new Map(), current = locale();
        sections.slice(0, -1).forEach((section, index) => {
          let following = sections[index + 1];
          following && labels.set(section.endsAtBlockId, translate(current, BREAK_LABEL[following.type]));
        });
        let decorations = [];
        return state.doc.forEach((node, offset) => {
          let label = labels.get(String(node.attrs.id));
          label && decorations.push(
            Decoration.node(offset, offset + node.nodeSize, {
              class: "dve-section-end",
              "data-section-break": label
            })
          );
        }), DecorationSet.create(state.doc, decorations);
      }
    }
  });
}

export { currentSectionIndex, insertSectionBreak, sectionBreaksPlugin };
