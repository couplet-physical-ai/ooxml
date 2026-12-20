// src/ink/math-recognizer.ts
var KEY = /* @__PURE__ */ Symbol.for("ooxml-ui.ink-math-recognizer"), slot = globalThis[KEY] ??= {
  current: void 0,
  listeners: /* @__PURE__ */ new Set()
};
function setInkMathRecognizer(recognizer) {
  slot.current = recognizer;
  for (let listener of slot.listeners) listener();
  return () => {
    slot.current === recognizer && recognizer && setInkMathRecognizer(void 0);
  };
}
function inkMathRecognizer() {
  return slot.current;
}
function onInkMathRecognizerChange(listener) {
  return slot.listeners.add(listener), () => {
    slot.listeners.delete(listener);
  };
}

export { inkMathRecognizer, onInkMathRecognizerChange, setInkMathRecognizer };
