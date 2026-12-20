import { useFollow } from '../../chunk-KEW6G7QA.js';
import { createEditorCollaboration } from '../../chunk-ICQQSLGX.js';
import '../../chunk-TFWW6BW4.js';
import '../../chunk-CACA5GSB.js';
import { useMemo } from 'react';

function useEditorCollaboration(ref) {
  let { controller, state } = useFollow(
    createEditorCollaboration,
    ref
  );
  return useMemo(() => {
    let { join, leave, reconnect } = controller;
    return { ...state, join, leave, reconnect };
  }, [controller, state]);
}

export { useEditorCollaboration };
