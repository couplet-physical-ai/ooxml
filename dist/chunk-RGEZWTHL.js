import { schema } from './chunk-QGWYIPRI.js';
import { NodeSelection } from 'prosemirror-state';

function parseDiagram(value) {
  if (typeof value == "string")
    try {
      let diagram = JSON.parse(value);
      return typeof diagram == "object" && diagram !== null ? diagram : void 0;
    } catch {
      return;
    }
}
function selectedDiagramNode(state) {
  let { selection } = state;
  return selection instanceof NodeSelection && selection.node.type === schema.nodes.image && typeof selection.node.attrs.diagram == "string" ? selection.node : void 0;
}
function selectedDiagram(state) {
  let node = selectedDiagramNode(state), diagram = node && parseDiagram(node.attrs.diagram);
  if (!(!node || !diagram))
    return {
      pos: state.selection.from,
      diagram,
      widthPx: Number(node.attrs.widthPx),
      heightPx: Number(node.attrs.heightPx)
    };
}

// src/docx/smartart-loader.ts
var kit, loading, loadedSmartArtKit = () => kit;
function loadSmartArtKit() {
  return loading ??= import('./smartart-kit-GRCS6YF4.js').then(
    (module) => kit = module,
    (error) => {
      throw loading = void 0, error;
    }
  ), loading;
}

export { loadSmartArtKit, loadedSmartArtKit, parseDiagram, selectedDiagram, selectedDiagramNode };
