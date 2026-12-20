'use strict';

var chunkYVDOX2TI_js = require('./chunk-YVDOX2TI.js');
require('./chunk-PIRHQTI4.js');

// src/ai.ts
function createAiAssistant(config) {
  return chunkYVDOX2TI_js.aiAssistants.register(config, chunkYVDOX2TI_js.AiChatPanelLazy);
}

exports.createAiAssistant = createAiAssistant;
