/**
 * Headless controllers: framework-free state owners that every binding adapts
 * with one generic store adapter. See `./controller` for the convention.
 *
 * @module render/controller
 */
export { createControllerStore } from './controller.js';
export type { ControllerStore, PptxController } from './controller.js';
export { createRibbonDisplayController, RIBBON_AUTO_COLLAPSE_MEDIA, } from './ribbon-display-controller.js';
export type { RibbonDisplayController, RibbonDisplayControllerOptions, RibbonDisplayKey, RibbonDisplayState, } from './ribbon-display-controller.js';
export { createEditorHistoryController } from './history-controller.js';
export type { EditorHistoryController, EditorHistoryControllerOptions, EditorHistoryState, } from './history-controller.js';
export { bindCollaborationHistory, collaborationHistoryReady, createCollaborationHistory, } from './collaboration-history.js';
export type { CollaborationHistory, CollaborationHistoryReadiness, CollaborationHistoryState, CollaborationHistoryTarget, } from './collaboration-history.js';
export { createAutosaveController } from './autosave-controller.js';
export type { AutosaveController, AutosaveControllerDeps, AutosaveControllerState, AutosaveEngineActivation, AutosaveTimers, PptxAutosaveStatus, PptxAutosaveStatusKind, } from './autosave-controller.js';
export { createAutosaveRecoveryController } from './autosave-recovery-controller.js';
export type { AutosaveRecoveryCheckInput, AutosaveRecoveryController, AutosaveRecoveryControllerDeps, AutosaveRecoveryState, } from './autosave-recovery-controller.js';
export { createCollaborationSessionController } from './collaboration-session-controller.js';
export type { CollaborationSessionController, CollaborationSessionControllerDeps, CollaborationSessionState, CollaborationSessionTimers, } from './collaboration-session-controller.js';
export { createAiAssistantRegistry } from './ai-assistant.js';
export type { AiAssistantRegistry, AiAssistantRegistryOptions, PptxAiAssistant, ResolveAiAssistantOptions, ResolvedAiAssistant, } from './ai-assistant.js';
export { createCustomShowsController } from './custom-shows-controller.js';
export type { CustomShowsController, CustomShowsDialogView, CustomShowsResult, CustomShowsSlideRow, CustomShowsState, } from './custom-shows-controller.js';
export { SAVE_PROGRESS_TEXT_KEYS, createSaveProgressController, withSaveProgress, saveProgressStatus, } from './save-progress-controller.js';
export type { SaveProgressController, SaveProgressState, SaveProgressStatus, } from './save-progress-controller.js';
export { createSaveRevisionController } from './save-revision.js';
export type { PptxSaveAcknowledgement, PptxSaveSnapshot, SaveRevisionController, SaveRevisionControllerDeps, } from './save-revision.js';
export { createFormatPaneController, formatSectionOpen } from './format-pane-controller.js';
export type { FormatPaneController, FormatPaneControllerDeps, FormatPaneRequest, FormatPaneReveal, FormatPaneState, } from './format-pane-controller.js';
export { createPresentationRehearsalController } from './presentation-rehearsal-controller.js';
export type { PresentationRehearsalController, PresentationRehearsalControllerOptions, PresentationRehearsalState, RehearsalTimers, } from './presentation-rehearsal-controller.js';
export { applyPresentationInk, createPresentationInkController, presentationInkBySlide, presentationInkOnSlide, presentationInkSlideCount, PRESENTATION_ERASER_RADIUS, PRESENTATION_HIGHLIGHTER_COLOR, PRESENTATION_HIGHLIGHTER_OPACITY, PRESENTATION_HIGHLIGHTER_WIDTH, PRESENTATION_PEN_COLOR, PRESENTATION_PEN_WIDTH, } from './presentation-ink-controller.js';
export type { PresentationAnnotationStroke, PresentationInkController, PresentationInkControllerOptions, PresentationInkState, PresentationInkTimers, } from './presentation-ink-controller.js';
export { createCommentsPanelController, findCommentInThread, INITIAL_COMMENTS_PANEL_STATE, replaceSlideComments, } from './comments-panel-controller.js';
export type { CommentsPanelController, CommentsPanelControllerDeps, CommentsPanelState, } from './comments-panel-controller.js';
export { createFindReplaceController } from './find-replace-controller.js';
export type { FindReplaceController, FindReplaceControllerState, FindReplaceMode, } from './find-replace-controller.js';
export { createSelectionPaneController, formatSelectionPaneLabel, SELECTION_PANE_TYPE_KEYS, selectionPaneLabel, selectionPaneRows, } from './selection-pane-controller.js';
export type { SelectionPaneController, SelectionPaneControllerDeps, SelectionPaneLabel, SelectionPaneRow, SelectionPaneState, } from './selection-pane-controller.js';
export { createSlideRailController, slideRailMenuEntries } from './slide-rail-controller.js';
export type { SlideRailClick, SlideRailCommands, SlideRailController, SlideRailControllerDeps, SlideRailMenuState, SlideRailState, } from './slide-rail-controller.js';
export { createSlideSorterController, slideSorterView } from './slide-sorter-controller.js';
export type { SlideSorterClickModifiers, SlideSorterCommand, SlideSorterController, SlideSorterControllerDeps, SlideSorterControllerOptions, SlideSorterControllerState, SlideSorterKeyEvent, SlideSorterMenuState, SlideSorterOperation, SlideSorterView, SlideSorterViewOptions, } from './slide-sorter-controller.js';
export { createPresenterSessionController } from './presenter-session-controller.js';
export type { PresenterSessionChannel, PresenterSessionController, PresenterSessionControllerDeps, PresenterSessionRole, PresenterSessionState, } from './presenter-session-controller.js';
export { createDefaultPresenterChannel, deferredPresenterSessionHostDeps, hostAudienceDeckSession, loadPresenterSessionDeck, PresenterSessionHandoffError, presenterSessionHostDeps, } from './presenter-session-host.js';
export type { PptxPresenterSessionOptions, PresenterSessionDeckContext, PresenterSessionHandoffStage, } from './presenter-session-host.js';
export { createProgressiveDeckController, decideProgressiveOperation, fillPendingSlides, isPendingSlide, pendingSlide, pendingSlideIndex, progressiveSearchScope, progressiveShowStep, } from './progressive-deck-controller.js';
export type { ProgressiveDeckController, ProgressiveDeckState, ProgressiveDecision, ProgressiveOperation, } from './progressive-deck-controller.js';
//# sourceMappingURL=index.d.ts.map