import { modifiedStamp } from './chunk-ZZUX2FBI.js';
import { protectWordCopy } from './chunk-LLGB4QNL.js';
import { findLocalizedControl } from './chunk-Z7YCQDRB.js';
import { saveDocx } from 'ooxml-core/docx';
import { Plugin } from 'prosemirror-state';
import { DocAttrStep } from 'prosemirror-transform';
import { REMOTE_TRANSACTION_META } from 'ooxml-core/docx/ui';
export { REMOTE_TRANSACTION_META, trackChangesPlugin } from 'ooxml-core/docx/ui';

// src/docx/forced-tracking.ts
var RECORDING = ["trackChanges", "trackFormatting"];
function withForcedTracking(model) {
  return model.trackChanges && model.trackFormatting !== false ? model : { ...model, trackChanges: true, trackFormatting: true };
}
function savedTracking(model, restore, opened) {
  if (!restore) return model;
  let { trackChanges: _changes, trackFormatting: _formatting, ...rest } = model;
  return {
    ...rest,
    ...opened.trackChanges !== void 0 && { trackChanges: opened.trackChanges },
    ...opened.trackFormatting !== void 0 && { trackFormatting: opened.trackFormatting }
  };
}
var stopsRecording = (tr) => tr.steps.some((step) => {
  if (!(step instanceof DocAttrStep)) return false;
  let { attr, value } = step;
  return RECORDING.includes(attr) && !value;
}), isRemote = (tr) => tr.getMeta("y-sync$") !== void 0 || !!tr.getMeta(REMOTE_TRANSACTION_META);
function forcedTrackingPlugin(isForced) {
  return new Plugin({
    filterTransaction: (tr) => !isForced() || isRemote(tr) || !stopsRecording(tr)
  });
}
function enforceTracking(view) {
  let { state } = view, tr = state.tr;
  state.doc.attrs.trackChanges || tr.setDocAttribute("trackChanges", true), state.doc.attrs.trackFormatting === false && tr.setDocAttribute("trackFormatting", true), tr.docChanged && view.dispatch(tr.setMeta("addToHistory", false));
}
function syncForcedTrackingControls(toolbar, forced) {
  if (!forced) return;
  let track = findLocalizedControl(toolbar, "Track changes");
  track && (track.setAttribute("aria-pressed", "true"), track.disabled = true);
  let options = findLocalizedControl(toolbar, "Tracking options");
  options && (options.disabled = true);
}

// src/docx/editor-save.ts
function saveEditorModel(core, projection, output = "source") {
  let { customization } = core.viewOptions, model = customization.forceTrackChanges && !core.collab.active ? savedTracking(projection, customization.restoreTrackingOnSave, core.trackingAtOpen) : projection, pending = new Map([...core.inserts.pendingMedia, ...core.collab.yjs?.media.all() ?? []]), media = pending.size ? pending : void 0;
  if (output === "doc") {
    let source = core.loaded;
    if (source?.binarySource !== "doc" || media)
      throw new Error("The original Word 97-2003 format cannot carry these changes.");
    if (!core.vba.hasProjectChanges) return source.save(model, media);
    let edit = core.vba.binaryProjectEdit("word");
    if (!source.saveBinaryWithVba || !edit)
      throw new Error("Save a .docm copy to keep the VBA changes.");
    return source.saveBinaryWithVba(model, edit.project).then((bytes) => {
      if (!edit.current() || core.loaded !== source)
        throw new Error("The VBA project changed while saving.");
      return bytes;
    });
  }
  let destination = output === "merged" ? { packageKind: "document", vbaProject: null } : output === "source" ? {} : { packageKind: output };
  if (core.loaded) {
    let options = { ...destination, modified: modifiedStamp(core.reviewAuthor) }, source = core.loaded, bytes = core.loaded.saveDocx ? core.loaded.saveDocx(model, media, options) : core.loaded.save(model, media, options);
    return output === "merged" && source.encryptedSource ? bytes.then((plain) => protectWordCopy(source, plain)) : bytes;
  }
  return saveDocx(model, media, destination);
}

export { enforceTracking, forcedTrackingPlugin, saveEditorModel, syncForcedTrackingControls, withForcedTracking };
