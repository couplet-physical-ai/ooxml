import { loadDesignGallery } from './chunk-QXQX7BJN.js';
import { parseWordDesignDefaults, withWordDesignDefaults } from 'ooxml-core/docx';

function wordDesignSeed(model, preferences) {
  try {
    let settings = parseWordDesignDefaults(preferences?.read());
    return { model: withWordDesignDefaults(model, settings), effectName: settings?.effectName };
  } catch {
    return { model, effectName: void 0 };
  }
}
var WORD_DESIGN_DEFAULT = "docx-design-default";
function restoreWordDesignEffect(core, name) {
  let theme = core.model.theme;
  if (!name || !theme) return;
  let generation = core.loadGeneration, pending = loadDesignGallery().then(([{ applySavedDesignEffect }, { THEME_EFFECT_PRESETS }]) => {
    if (core.loadGeneration !== generation || core.model.theme !== theme || core.collab.active)
      return;
    let preset = THEME_EFFECT_PRESETS.find((preset2) => preset2.name === name);
    preset && applySavedDesignEffect(core, {
      ...theme,
      formatScheme: structuredClone(preset.formatScheme)
    });
  }).catch(() => {
  }).finally(() => {
    core.pendingWordDesign === pending && (core.pendingWordDesign = void 0);
  });
  core.pendingWordDesign = pending;
}

export { WORD_DESIGN_DEFAULT, restoreWordDesignEffect, wordDesignSeed };
