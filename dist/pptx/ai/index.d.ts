/**
 * `pptx-viewer-shared/ai` - framework-agnostic AI assistant core.
 *
 * This barrel is the public surface of the AI subpath. Bindings import the
 * bridge contract, session builder, config types, and (for the Vanilla binding
 * / tests) the {@link VanillaChat} adapter from here. Hosts building a backend
 * route import the schema-only tool set and system prompt from `./server`.
 *
 * The `ai` SDK is an OPTIONAL peer: nothing here imports it at runtime except
 * through the guarded {@link loadAiSdk}, so bundling this module never forces
 * the SDK to be installed.
 */
export { isAiAvailable, loadAiSdk, resetAiSdkCache } from './loader.js';
export type { AiSdkModule } from './loader.js';
export { deckDataFieldChanged } from './deck-data-diff.js';
export { createPptxAiBridge, pptxAiDeckTitle } from './bridge-factory.js';
export type { PptxAiBridgePort, PptxAiCanvasSize } from './bridge-factory.js';
export { checkPptxAiBridgeReadsItsWrites } from './bridge-contract.js';
export { AI_TOOL_FLASH_MS, aiFixDirective, createPptxAiPanelController, isAiFocusPinned, resolveAiEffectiveTargets, } from './panel-controller.js';
export type { PptxAiPanelController, PptxAiPanelControllerDeps, PptxAiPanelState, PptxAiPrefill, } from './panel-controller.js';
export { resolveChatTransport } from './config.js';
export type { PptxAiConfig, PptxAiConnection, PptxAiContextStrategy, PptxAiHistoryHooks, PptxAiToolName, PptxAiUIMessage, PptxAiWritePolicy, ResolveTransportOptions, } from './config.js';
export type { PptxAiBridge, PptxAiDataUpdater, PptxAiDeckMeta, PptxAiElementUpdate, PptxAiFocusedTarget, PptxAiNotifyLevel, PptxAiSlidesUpdater, } from './bridge.js';
export { buildDeckContext, buildFocusedTargetsContext } from './focused-context.js';
export type { FocusedContextOptions } from './focused-context.js';
export { ProposalStore } from './proposals.js';
export type { ProposalCommit, ProposalView, ProposedWrite, StagedProposal } from './proposals.js';
export { DEFAULT_RUN_LIMITS, RunLimitError } from './run-limits.js';
export type { PptxAiFinishReason, PptxAiRunFinish, PptxAiRunLimit, PptxAiRunLimits, } from './run-limits.js';
export { canAcceptAllProposals, diffSlides, humanizeDiffLine } from './proposals-diff.js';
export { buildDeckOutline, buildSlideMarkdown, clampToTokenBudget, estimateTokens, slideTitle, } from './context.js';
export { BASE_SYSTEM_PROMPT, buildSystemPrompt } from './system-prompt.js';
export { allToolNames, BESPOKE_TOOL_ENTRIES, buildToolExecutors, buildToolSet, enabledToolNames, MCP_TOOL_ENTRIES, requireElement, requireSlide, routeWrite, runSharedTool, } from './tools/index.js';
export type { AiToolContext, AiToolExecutor, BespokeToolName, BoundExecutor, McpToolName, SharedToolCommit, SharedToolSpec, WriteRouteResult, } from './tools/index.js';
export { createAiChatSession } from './session.js';
export type { PptxAiChatSession } from './session.js';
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
export { computeFocusTargets, focusTargetChips, isTwoTableFocus, mergeTablesDirective, } from './focus-targets.js';
export type { AiCanvasHighlight, FocusChip, FocusSelectionInput } from './focus-targets.js';
export { createAiChatHistoryController, deckIdFromBridge, deriveChatTitle, newChatId, } from './chat-history-controller.js';
export type { AiChatHistoryController, AiChatHistoryControllerDeps, } from './chat-history-controller.js';
export { createVanillaChat } from './vanilla-chat.js';
export type { VanillaChatController, VanillaChatSnapshot } from './vanilla-chat.js';
export { buildPptxAiSystemPrompt, buildPptxAiTools } from './server.js';
export { applyElementUpdate, applyShapeStyleUpdate, applyTextUpdate } from './tools/mutations.js';
export { mergeTableElements } from './table-merge.js';
export type { MergeTableOptions, TableMergeDirection } from './table-merge.js';
export { extractReadyToolCalls, toRenderableParts } from './ui-parts.js';
export type { AiUiMessage, ReadyToolCall, RenderablePart, RenderableTextPart, RenderableToolPart, } from './ui-parts.js';
export { describeToolActivity, summarizeToolArgs, toolLabel } from './tool-summary.js';
export type { ToolActivity, ToolActivityIcon, ToolActivityTense } from './tool-summary.js';
export { toolCanvasTarget } from './tool-target.js';
export type { ToolCanvasTarget } from './tool-target.js';
export { createAiAssistantRegistry } from '../render/controller/ai-assistant.js';
export type { AiAssistantRegistry, AiAssistantRegistryOptions, PptxAiAssistant, ResolveAiAssistantOptions, ResolvedAiAssistant, } from '../render/controller/ai-assistant.js';
//# sourceMappingURL=index.d.ts.map