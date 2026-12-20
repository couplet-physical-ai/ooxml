import { visioVbaHost, VbaHostError } from 'ooxml-core/vba/run';
import { readVisioPageCells, visioResultEdit } from 'ooxml-core/visio';

// src/visio/vba-host.ts
function drawingVbaHost(controller, name, editable, signal) {
  let source = controller.sourceGeneration, current = () => {
    if (signal.aborted || controller.destroyed || source !== controller.sourceGeneration || controller.state.loading || !controller.state.document)
      throw new VbaHostError(424);
    return controller.state.document;
  }, requireWrite = () => {
    if (current(), !editable() || !controller.canEdit || controller.isPreviewing || controller.state.edit.busy)
      throw new VbaHostError(70);
  }, generation = controller.documentGeneration, epoch = {}, cells;
  async function cell(page, shape, name2) {
    let before = generation;
    try {
      if (!cells || cells.page !== page || cells.generation !== before) {
        let lookup2 = readVisioPageCells(controller.exportVsdx().bytes, page);
        cells = { page, generation: before, lookup: lookup2 };
      }
      let lookup = await cells.lookup;
      if (current(), before !== controller.documentGeneration) throw new VbaHostError(424);
      return lookup(shape, name2);
    } catch (error) {
      throw error instanceof VbaHostError ? error : new VbaHostError(5, "The ShapeSheet cell is unavailable.");
    }
  }
  async function commit(run, plan) {
    requireWrite();
    let before = generation, allowed = () => !run?.aborted && !signal.aborted && editable() && !controller.isPreviewing && controller.sourceGeneration === source && controller.documentGeneration === before;
    if (!allowed()) throw new VbaHostError(70);
    if ((await controller.commitTextEdit()).status !== "unchanged" || !allowed()) throw new VbaHostError(70);
    try {
      let edit = await plan();
      if (requireWrite(), !allowed()) throw new VbaHostError(70);
      if (!edit) return;
      await controller.applyEdits([edit], allowed);
    } catch (error) {
      throw error instanceof VbaHostError ? error : new VbaHostError(70);
    }
    if (current(), controller.documentGeneration !== before + 1) throw new VbaHostError(424);
    generation = controller.documentGeneration;
  }
  return visioVbaHost({
    name,
    writableText: true,
    writableShapes: true,
    activePage: () => controller.state.pageIndex,
    pages: () => {
      let drawing = current();
      generation !== controller.documentGeneration && (generation = controller.documentGeneration, epoch = {});
      let handle = epoch;
      return drawing.pages.map((page) => {
        let resolve = () => {
          let document = current();
          if (handle !== epoch || generation !== controller.documentGeneration)
            throw new VbaHostError(424);
          if (document === drawing) return page;
          let live = document.pages.filter((item) => item.id === page.id);
          if (live.length !== 1 || !live[0]) throw new VbaHostError(424);
          return live[0];
        };
        return {
          name: page.name,
          get index() {
            return current().pages.indexOf(resolve()) + 1;
          },
          pageSheet: {
            name: "ThePage",
            shapeType: 1,
            cell: (name2) => cell(resolve().id, void 0, name2)
          },
          ...page.nameU && { nameU: page.nameU },
          background: page.isBackground,
          id: Number(page.id),
          get shapes() {
            function children(list, nested = false) {
              let original = list();
              return original.map((shape) => {
                let target = () => {
                  let live = list();
                  if (live === original) return shape;
                  let matches = live.filter((item2) => item2.id === shape.id), item = matches[0];
                  if (!item || matches.length !== 1 || item.uniqueId !== shape.uniqueId)
                    throw new VbaHostError(424);
                  return item;
                }, read = () => target().text.plainText;
                return {
                  name: shape.name,
                  shapeType: shape.visibility?.guide ? 5 : shape.kind === "foreign" ? 4 : shape.kind === "group" ? 2 : 3,
                  oneD: shape.kind === "connector" && !shape.visibility?.guide,
                  cell: (key) => cell(resolve().id, target().id, key),
                  ...shape.nameU && { nameU: shape.nameU },
                  ...shape.uniqueId && { uniqueId: shape.uniqueId },
                  .../^\d+$/u.test(shape.id) && { id: Number(shape.id) },
                  get children() {
                    return children(() => target().children, true);
                  },
                  get text() {
                    return read();
                  },
                  replaceText(text, run) {
                    return commit(
                      run,
                      async () => read() === text ? void 0 : {
                        type: "replace-plain-text",
                        pageId: page.id,
                        shapeId: shape.id,
                        text
                      }
                    );
                  },
                  setResultIU(key, value, run) {
                    return commit(run, async () => {
                      let live = target();
                      if (nested || live.kind === "connector" || live.visibility?.guide)
                        throw new VbaHostError(70);
                      return visioResultEdit(
                        page.id,
                        live.id,
                        (name2) => cell(resolve().id, target().id, name2),
                        key,
                        value
                      );
                    });
                  }
                };
              });
            }
            return children(() => resolve().shapes);
          }
        };
      });
    }
  });
}

export { drawingVbaHost };
