import { aiAssistants, AiChatPanelLazy } from './chunk-LCNDLVIQ.mjs';
import './chunk-UV2HVMKZ.mjs';

// src/ai.ts
function createAiAssistant(config) {
  return aiAssistants.register(config, AiChatPanelLazy);
}

export { createAiAssistant };
