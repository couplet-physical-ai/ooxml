import { createEditorAssistant } from '../../chunk-E2E7NPZH.js';
import { useFollow } from '../../chunk-KEW6G7QA.js';
import '../../chunk-TFWW6BW4.js';
import '../../chunk-CACA5GSB.js';
import { useMemo, useCallback, useSyncExternalStore } from 'react';

function useEditorAssistant(format, ref, options = {}) {
  let { controller, state } = useFollow(
    () => createEditorAssistant(format, options),
    ref,
    (assistant) => assistant.update(options)
  ), { bridge } = controller;
  return useMemo(() => {
    let { describe, call, approve, reject } = controller;
    return { ...state, describe, call, approve, reject, bridge };
  }, [controller, state, bridge]);
}
function useAssistantBridge(bridge) {
  let subscribe = useCallback((onChange) => bridge.subscribe(onChange), [bridge]);
  return useSyncExternalStore(subscribe, bridge.getSnapshot, bridge.getSnapshot);
}

export { useAssistantBridge, useEditorAssistant };
