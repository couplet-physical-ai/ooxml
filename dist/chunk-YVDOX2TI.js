'use strict';

var host = require('ooxml-ui/pptx/ai/host');
var react = require('react');
var lu = require('react-icons/lu');
var jsxRuntime = require('react/jsx-runtime');

// src/viewer/ai-assistant-registry.ts
var aiAssistants = host.createAiAssistantRegistry({
  owner: "pptx-react-viewer"
});
var AiChatPanel = /* @__PURE__ */ react.lazy(async () => {
  const [{ useChat }, { default: Panel }] = await Promise.all([
    import('@ai-sdk/react'),
    import('./AiChatPanel-YHAYCPJ7.js')
  ]);
  function BoundAiChatPanel(props) {
    return /* @__PURE__ */ jsxRuntime.jsx(Panel, { ...props, useChat });
  }
  return { default: BoundAiChatPanel };
});
function AiChatPanelLazy(props) {
  return /* @__PURE__ */ jsxRuntime.jsx(
    react.Suspense,
    {
      fallback: /* @__PURE__ */ jsxRuntime.jsx(
        "div",
        {
          className: "absolute right-0 top-0 z-30 flex h-full w-80 items-center justify-center border-l border-border bg-card text-muted-foreground max-md:inset-x-0 max-md:top-auto max-md:bottom-0 max-md:h-[75dvh] max-md:w-full max-md:rounded-t-2xl max-md:border-l-0 max-md:border-t max-md:shadow-2xl",
          style: props.panelWidth ? { width: props.panelWidth } : void 0,
          children: /* @__PURE__ */ jsxRuntime.jsx(lu.LuLoaderCircle, { className: "w-5 h-5 animate-spin" })
        }
      ),
      children: /* @__PURE__ */ jsxRuntime.jsx(AiChatPanel, { ...props })
    }
  );
}

exports.AiChatPanelLazy = AiChatPanelLazy;
exports.aiAssistants = aiAssistants;
