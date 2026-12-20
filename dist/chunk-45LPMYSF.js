import { createHostFonts } from './chunk-XI5HL4OA.js';
import { hostFontsSettled } from './chunk-XGNGEFUC.js';

// src/fonts/frame-fonts.ts
function registerFrameFonts(frame, fonts) {
  if (!fonts?.length || !frame.fonts) return;
  let registered = createHostFonts(frame.fonts, { announce: false });
  return registered.set(fonts), { ready: hostFontsSettled(registered), dispose: () => registered.dispose() };
}

export { registerFrameFonts };
