/**
 * `ooxml-ui/pptx/ai/host`: the part of the AI assistant core with no SDK runtime imports.
 *
 * A viewer needs these helpers even when the host never opens the chat: the deck bridge
 * (`createPptxAiBridge`, focus targets, the deck-data change check, element updates), the
 * panel controller, the canvas change overlay and its animator, and the stored chat history
 * with its log export. The full `ooxml-ui/pptx/ai` barrel also carries the chat session, the
 * tool registry and the server tool set, which reach the optional `ai` SDK, `zod` and the
 * automation schemas. Nothing reachable from this entry imports any of those at runtime
 * (`host.test.ts` checks it), so a binding's main entry can use it without pulling the
 * assistant runtime into the host's initial bundle.
 *
 * This is about runtime imports only. The type declarations still reference SDK types (the
 * stored chat history and log export name the `ai` package's `UIMessage`), so type checking a
 * consumer resolves `ai` types the same way the full barrel does.
 *
 * Every export here is also exported, unchanged, from `ooxml-ui/pptx/ai`.
 */
export { deckDataFieldChanged } from './deck-data-diff.js';
export { createPptxAiBridge, pptxAiDeckTitle } from './bridge-factory.js';
export type { PptxAiBridgePort, PptxAiCanvasSize } from './bridge-factory.js';
export { checkPptxAiBridgeReadsItsWrites } from './bridge-contract.js';
export { AI_TOOL_FLASH_MS, aiFixDirective, createPptxAiPanelController, isAiFocusPinned, resolveAiEffectiveTargets, } from './panel-controller.js';
export type { PptxAiPanelController, PptxAiPanelControllerDeps, PptxAiPanelState, PptxAiPrefill, } from './panel-controller.js';
export type { PptxAiBridge, PptxAiDataUpdater, PptxAiDeckMeta, PptxAiElementUpdate, PptxAiFocusedTarget, PptxAiNotifyLevel, PptxAiSlidesUpdater, } from './bridge.js';
export { computeFocusTargets, focusTargetChips, isTwoTableFocus, mergeTablesDirective, } from './focus-targets.js';
export type { AiCanvasHighlight, FocusChip, FocusSelectionInput } from './focus-targets.js';
export { createAiChangeAnimator, resolveChangeAnimationConfig } from './change-animator.js';
export type { AiChangeAnimationConfig, AiChangeAnimator, AiChangeBatch, ResolvedAiChangeAnimationConfig, } from './change-animator.js';
export { diffChangedElements } from './change-diff.js';
export type { AiChangeBounds, AiChangeKind, AiElementChange } from './change-diff.js';
export { AI_CHANGE_ATTR, aiChangeAnimationCss, changeGhostStyle } from './change-animation-css.js';
export type { GhostStyle } from './change-animation-css.js';
export { createChatHistoryStore } from './chat-history-store.js';
export type { PptxAiChatStore, PptxAiChatSummary, PptxAiStoredChat } from './chat-history-store.js';
export { buildChatLogExport, buildChatLogMarkdown, collectStoredChats, exportAiChatLogs, toLogChat, toolCallLine, } from './chat-log-export.js';
export type { AiLogChat, AiLogExport, AiLogFormat, AiLogMessage, AiLogToolCall, BuildChatLogOptions, ExportAiChatLogsMeta, SaveChatLogFile, } from './chat-log-export.js';
export { applyElementUpdate, applyShapeStyleUpdate, applyTextUpdate } from './tools/mutations.js';
export type { ToolCanvasTarget } from './tool-target.js';
export { createAiChatHistoryController, deckIdFromBridge } from './chat-history-controller.js';
export { canAcceptAllProposals, humanizeDiffLine } from './proposals-diff.js';
export { toRenderableParts } from './ui-parts.js';
export { describeToolActivity, summarizeToolArgs, toolLabel } from './tool-summary.js';
export { toolCanvasTarget } from './tool-target.js';
export { createAiAssistantRegistry } from '../render/controller/ai-assistant.js';
export type { AiAssistantRegistry, AiAssistantRegistryOptions, PptxAiAssistant, ResolveAiAssistantOptions, ResolvedAiAssistant, } from '../render/controller/ai-assistant.js';
//# sourceMappingURL=host.d.ts.map