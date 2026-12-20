import './chunk-UV2HVMKZ.mjs';
import { mountModel3D } from 'ooxml-ui/pptx';
import { useRef, useEffect } from 'react';
import { jsx } from 'react/jsx-runtime';

function Model3DScene({
  modelUrl,
  interactive,
  width,
  height,
  scene
}) {
  const containerRef = useRef(null);
  const handleRef = useRef(null);
  useEffect(() => {
    const container = containerRef.current;
    if (!container) {
      return;
    }
    let disposed = false;
    void mountModel3D(container, modelUrl, { width, height, interactive, scene }).then((handle) => {
      if (disposed) {
        handle.dispose();
      } else {
        handleRef.current = handle;
      }
      return void 0;
    });
    return () => {
      disposed = true;
      handleRef.current?.dispose();
      handleRef.current = null;
    };
  }, [modelUrl, scene]);
  useEffect(() => {
    handleRef.current?.setInteractive(interactive);
  }, [interactive]);
  useEffect(() => {
    handleRef.current?.resize(width, height);
  }, [width, height]);
  return /* @__PURE__ */ jsx(
    "div",
    {
      ref: containerRef,
      style: {
        width,
        height,
        willChange: "transform"
      }
    }
  );
}

export { Model3DScene as default };
