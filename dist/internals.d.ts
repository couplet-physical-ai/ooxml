import * as ooxml_ui_pptx from 'ooxml-ui/pptx';
import { CollaborationFailure, CollaborationRole, CollaborationConfig, HistoryTheme, PowerPointViewerAPI, ViewerCustomizationApi, PptxAutosaveStatus, ShapeAdjustmentHandleDescriptor, EditorHistoryController, ChangeCaseMode, ResolvedKeyboardCustomization, FindResult, EditorImagePasteOptions, InlineRichPasteOptions, TextBoxBounds, InsertChartKind, InsertChartOptions, HyperlinkEditData, BuildingBlockResult, PasteSpecialFormat, SlidePasteRequest, SlideTemplateId, ElementRenderErrorHandler as ElementRenderErrorHandler$1, MorphTransitionPlan, ElementAnimationState, ShowAutoAdvanceState, ZoomNavigationTarget, PresentationSnapshot, DocumentStorage, InlineTextDraftSink, ViewerMode, ShapeAdjustmentDragState, GestureKind, PointerLike, InlineTextEditSnapshot, InlineListReadResult, FreeformToolKind, CollaborationLivePatcher, DeckWebfontProgress, SlideSizeEmu, ElementClipboardPayload, FormatPaneController, CropSession, FontEmbeddingDescriptor, ListConversionScope, MasterViewTarget, ViewportFitOptions, UseViewerBuildingBlocksActionsOptions, CollaborationInput, GoogleFontsOption, HostFont, PptxLoadLimits, PptxPresenterSessionOptions, ToolbarActionId, SlidesPaneLayoutGalleryRequest, CollaborationShellState, CollaborationState, PictureRibbonState, RibbonDisplayController, AnimationApplyGroup, CommitRibbonAnimations, RibbonViewZoom, ReviewCommentsHost, RulerUnit, FieldSubstitutionContext, EditPointsCommandId, EditPointsElementPatch, ViewerExternalContentBar, ViewerBuildingBlockActions, PresentationPointerTool, RunProgramNotice, PresenterSessionHandoffError, BorrowedCollaborationAwareness, CollabLoadOrigin, PresentationAnnotationStroke, AuthoredSlideRange, DocumentSaveReason, FragmentedLayer, PrintSettings, ThemeEditorEdit, CompareResult, ReadOnlyRecommendation, CompatibilityWarningToast, PptxHostFonts, PdfExportSettings, VectorPdfExportResult, DeviceOrientation, ResolvedCustomization, AutosaveRecord, DeckSavePurpose, ShowAutoAdvanceTimer, ZoomExcursion, TouchGestureCallbacks, SelectionZoomBounds, HostFontsOption, ViewerAutosaveStatus, ViewerOptionsStore, ViewerOptions, AutosaveRecoveryPrompt, VirtualizedRange, ToolbarTabId } from 'ooxml-ui/pptx';
export { CINEMATIC_TRANSITION_KEYFRAMES, CollaborationConfig, DEFAULT_MORPH_DURATION_MS, DEFAULT_TRANSITION_DURATION_MS, DeviceOrientation, EASE, INSTANT, MOBILE_BREAKPOINT, P14_TRANSITION_KEYFRAMES, P14_TRANSITION_KEYFRAMES_2, P14_TRANSITION_KEYFRAMES_ALL, RANDOM_ELIGIBLE_TYPES, ResolvedDirection, ResolvedDirection8, SLIDE_TRANSITION_KEYFRAMES, SLIDE_TRANSITION_KEYFRAMES_CSS, SlideTransitionAnimations, TABLET_BREAKPOINT, TRANSITION_SPEED_DURATION_MS, TouchGestureCallbacks, VirtualizedRange, WHEEL_SPOKE_COUNTS, computeVirtualRange, getCinematicTransitionAnimations, getP14TransitionAnimations, getSlideTransitionAnimations, resolveDirection, resolveDirection8, resolveOrientation, resolveSlideTransition, resolveTransitionDurationMs, resolveWheelSpokeCount } from 'ooxml-ui/pptx';
import * as pptx from 'ooxml-core/pptx';
import { PptxSlide, PptxElement, PptxElementAnimation, TextStyle, PptxSection, PptxHeaderFooter, PptxTheme, PptxSlideMaster, ShapeStyle, PptxCommentMention, SmartArtLayout, InkPptxElement, ShapePptxElement, MergeShapeOperation, PptxSlideTransition, PptxAction, PptxModernCommentAuthor, ParsedTableStyleMap, PptxThemeOption, PptxCustomShow, PptxPresentationProperties, PptxViewProperties, PptxNotesMaster, PptxHandoutMaster, PptxCustomProperty, PptxTagCollection, PptxCoreProperties, PptxAppProperties, PptxEmbeddedFont, SignatureSummary, MasterViewTab, PptxSlideLayout, PptxHandler, PptxLayoutOption, PptxLayoutPreview, PptxComment, ConnectorPptxElement, PptxThemePreset, PptxThemeColorScheme, PptxThemeFontScheme, PptxData, PptxHandlerSaveOptions, PptxSaveFormat, TextSegment, PptxModifyVerifier } from 'ooxml-core/pptx';
import { UpdateRefusalCode, CollaborationWriteBackState } from 'ooxml-core/collab';
import * as Y from 'yjs';
import { Doc } from 'yjs';
import React$1, { MutableRefObject, Dispatch, SetStateAction, RefObject, ForwardedRef } from 'react';

function _mergeNamespaces(n, m) {
  m.forEach(function (e) {
    e && typeof e !== 'string' && !Array.isArray(e) && Object.keys(e).forEach(function (k) {
      if (k !== 'default' && !(k in n)) {
        var d = Object.getOwnPropertyDescriptor(e, k);
        Object.defineProperty(n, k, d.get ? d : {
          enumerable: true,
          get: function () { return e[k]; }
        });
      }
    });
  });
  return Object.freeze(n);
}

var pptx_viewer_core = /*#__PURE__*/_mergeNamespaces({
  __proto__: null
}, [pptx]);

/**
 * Union of all shape preset types that the viewer can insert or render.
 * Maps to OOXML `a:prstGeom` preset values (e.g. "rect", "ellipse").
 * Includes basic shapes, arrows, connectors, and freeform paths.
 */
type SupportedShapeType = 'rect' | 'roundRect' | 'ellipse' | 'triangle' | 'rtTriangle' | 'diamond' | 'cylinder' | 'parallelogram' | 'trapezoid' | 'pentagon' | 'hexagon' | 'octagon' | 'chevron' | 'star5' | 'star6' | 'star8' | 'plus' | 'heart' | 'cloud' | 'sun' | 'moon' | 'pie' | 'plaque' | 'teardrop' | 'line' | 'rtArrow' | 'leftArrow' | 'upArrow' | 'downArrow' | 'connector' | 'freeform';
/** The pixel dimensions of the slide canvas (presentation slide size). */
interface CanvasSize {
  /** Width of the canvas in CSS pixels. */
  width: number;
  /** Height of the canvas in CSS pixels. */
  height: number;
}
/**
 * Tracks the state of an ongoing element drag operation.
 * Created on pointer-down and destroyed on pointer-up.
 * During the drag, position changes are applied directly to DOM elements
 * for performance (bypassing React state) and committed to state on completion.
 */
interface DragState {
  /** ID of the primary element being dragged. */
  elementId: string;
  /** Client X coordinate at the start of the drag. */
  startClientX: number;
  /** Client Y coordinate at the start of the drag. */
  startClientY: number;
  /** Original positions of all selected elements, keyed by element ID. */
  startPositionsById: Record<string, {
    x: number;
    y: number;
  }>;
  /** DOM elements cached at drag-start to avoid per-frame querySelector calls. */
  domEls: Map<string, HTMLElement>;
  /** Whether the pointer has actually moved since the drag started. */
  moved: boolean;
  /** Accumulated delta, stored during DOM-only drag, committed on pointerup. */
  lastDx: number;
  lastDy: number;
}
/** Handle used as the resize anchor point (corners + edge midpoints). */
type ResizeHandle = 'nw' | 'ne' | 'sw' | 'se' | 'n' | 's' | 'e' | 'w';
/**
 * Tracks the state of an ongoing element resize operation.
 * Uses direct DOM manipulation during the resize for performance,
 * then commits the final geometry to React state on pointer-up.
 */
interface ResizeState {
  /** ID of the element being resized. */
  elementId: string;
  /** Client X coordinate at the start of the resize. */
  startClientX: number;
  /** Client Y coordinate at the start of the resize. */
  startClientY: number;
  /** Original X position of the element. */
  startX: number;
  /** Original Y position of the element. */
  startY: number;
  /** Original width of the element. */
  startWidth: number;
  /** Original height of the element. */
  startHeight: number;
  /** Which handle initiated the resize. */
  handle: ResizeHandle;
  /** Whether the pointer has actually moved since the resize started. */
  moved: boolean;
  /** DOM element cached at resize-start to avoid per-frame querySelector calls. */
  domEl: HTMLElement | null;
  /** Accumulated final geometry, committed on pointerup. */
  lastX: number;
  lastY: number;
  lastWidth: number;
  lastHeight: number;
}
/**
 * A snapshot of editor state captured for undo/redo history.
 * Contains the full slide deck state at a point in time so that
 * any editing operation can be reverted or replayed.
 */
interface EditorHistorySnapshot {
  width: number;
  height: number;
  activeSlideIndex: number;
  slides: PptxSlide[];
  sections?: pptx_viewer_core.PptxSection[];
  templateElementsBySlideId: Record<string, PptxElement[]>;
  /** The theme at that point, so undoing a theme pick puts the theme back with the slides. */
  theme?: HistoryTheme;
  actionLabel?: string;
}
/** Connection lifecycle states for the Yjs WebSocket provider. */
type ConnectionStatus = 'disconnected' | 'connecting' | 'connected' | 'error';
/**
 * Presence data broadcast to other participants.
 * Cursor position is relative to the slide canvas (0..canvasWidth, 0..canvasHeight).
 */
interface UserPresence {
  /** Unique client ID (assigned by Yjs awareness). */
  clientId: number;
  /** Sanitised display name. */
  userName: string;
  /** Optional avatar URL (validated). */
  userAvatar?: string;
  /** Hex colour for the user's cursor ring. */
  userColor: string;
  /** Slide index the user is currently viewing. */
  activeSlideIndex: number;
  /** Cursor X on the canvas (clamped to slide bounds). */
  cursorX: number;
  /** Cursor Y on the canvas (clamped to slide bounds). */
  cursorY: number;
  /** ISO timestamp of last update (for stale-presence cleanup). */
  lastUpdated: string;
  /** Optional currently selected element ID. */
  selectedElementId?: string;
  /** Role in the session (owner, viewer, or collaborator). */
  role?: CollaborationRole;
}
/** Value exposed by `CollaborationContext`. */
interface CollaborationContextValue {
  /** Current WebSocket connection status. */
  status: ConnectionStatus;
  /** Why the session failed to start while `status` is `error`; `null` otherwise. */
  failure: CollaborationFailure | null;
  /** Presence data for all remote users (excludes the local user). */
  remoteUsers: UserPresence[];
  /** Broadcast the local user's presence state. */
  broadcastPresence: (update: Partial<Omit<UserPresence, 'clientId'>>) => void;
  /** Total number of connected users (including local). */
  connectedCount: number;
  /** The collaboration config that was provided. */
  config: CollaborationConfig;
  /** The Yjs document (for document sync). */
  doc: Doc | null;
  /**
   * Whether the provider completed its initial document sync (or the
   * first-write grace period elapsed). Local doc writes are gated on this.
   */
  synced: boolean;
  /** Manually retry the WebSocket connection after a timeout or error. */
  retry: () => void;
  /** Why sharing stopped, when an update from the room was refused (status `error`). */
  refusal?: UpdateRefusalCode | null;
  /** The local awareness client id, once the session has one. */
  clientId?: number | null;
  /** The owner's write-back status, as the document sync last reported it. */
  writeBack?: CollaborationWriteBackState | undefined;
  /** Called by the document sync with the write-back status (undefined clears it). */
  reportWriteBack?: (state: CollaborationWriteBackState | undefined) => void;
}
/**
 * Base handle interface for file viewer components.
 * Defined locally to avoid dependency on external file-viewer plugin packages.
 * Provides a standard `getContent` method used by the host application to
 * retrieve the current file content (e.g. for saving).
 */
interface FileViewerHandle {
  /** Get the current content of the file (for saving) */
  getContent: () => Promise<string | Uint8Array>;
}
/** Tracks the position and target element of an open context menu. */
interface ElementContextMenuState {
  x: number;
  y: number;
  elementId: string;
}
/** Tracks the position of an open empty-canvas (no element hit) context menu. */
interface CanvasContextMenuState {
  x: number;
  y: number;
}
/** Identifies an action triggered from the element right-click context menu. */
type ElementContextMenuAction = 'copy' | 'cut' | 'paste' | 'duplicate' | 'delete' | 'bring-forward' | 'send-backward' | 'bring-front' | 'send-back' | 'bringForward' | 'sendBackward' | 'bringToFront' | 'sendToBack' | 'comment' | 'addComment' | 'group' | 'ungroup' | 'editPoints' | 'edit-points' | 'editHyperlink' | 'edit-text' | 'save-as-picture' | 'edit-alt-text' | 'size-and-position' | 'format-shape';
/**
 * State of an active marquee (rubber-band) selection rectangle.
 * Created when the user clicks and drags on the canvas background,
 * and used to compute which elements fall within the selection area.
 */
interface MarqueeSelectionState {
  startX: number;
  startY: number;
  currentX: number;
  currentY: number;
  additive: boolean;
  baseSelectionIds?: string[];
}
/** Tracks which table cell is selected and/or actively being edited. */
interface TableCellEditorState {
  rowIndex: number;
  columnIndex: number;
  /** When true the cell has an active text input. */
  isEditing?: boolean;
  /** Where the caret starts when editing begins (Tab selects the cell's text). */
  caret?: ooxml_ui_pptx.TableCellCaret;
  /** Optional multi-cell selection (Shift+Click range). Each entry is {row, col}. */
  selectedCells?: Array<{
    row: number;
    col: number;
  }>;
}
/** Runtime state for a single element's animation during presentation mode. */
interface PresentationAnimationRuntime {
  elementId: string;
  state: 'hidden' | 'entering' | 'visible';
  animation: PptxElementAnimation;
}
/**
 * Groups slides into named sections for the slides pane sidebar.
 * Corresponds to OOXML `p15:section` elements in `presentation.xml`.
 */
interface SlideSectionGroup {
  id: string;
  label: string;
  slideIndexes: number[];
  /** Section highlight color from p15:sectionPr. */
  color?: string;
  /** Whether the section should start collapsed (from p15:sectionPr). */
  defaultCollapsed?: boolean;
}
/** Identifies one of the ribbon-style toolbar tabs (home, insert, text, etc.). */
type ToolbarSection = 'file' | 'home' | 'insert' | 'text' | 'arrange' | 'draw' | 'design' | 'transitions' | 'animations' | 'slideShow' | 'record' | 'review' | 'view' | 'help';
/** The active drawing/inking tool selected in the Draw toolbar tab. */
type DrawingTool = 'select' | 'pen' | 'highlighter' | 'eraser' | 'freeform';
/** An accessibility audit finding (missing alt text, reading order issues, etc.). */
interface AccessibilityIssue {
  slideIndex: number;
  elementId?: string;
  severity: 'error' | 'warning' | 'info';
  message: string;
}
interface PowerPointViewerHandle extends FileViewerHandle, PowerPointViewerAPI, ViewerCustomizationApi {
  getContent: () => Promise<Uint8Array>;
}

interface ToolbarProps {
  picture?: Omit<PictureRibbonState, 'translate' | 'altText' | 'selectionPane'>;
  fileName?: string;
  mode: ViewerMode;
  canEdit: boolean;
  /**
   * True when `canEdit` is false because Trust Center > "Open presentations
   * in Protected View" is on (not because the host itself withheld edit
   * permission). Turns the toolbar's read-only badge into an "Enable
   * Editing" action.
   */
  isProtectedView?: boolean;
  /** Drops the Protected View override for this session. Only offered when `isProtectedView` is true. */
  onEnableEditing?: () => void;
  /**
   * The viewer's Ribbon Display Options controller. Optional: a ribbon rendered on its own
   * stays in the default "always" mode.
   */
  ribbonDisplay?: RibbonDisplayController;
  isNarrowViewport: boolean;
  isSidebarCollapsed: boolean;
  isInspectorPaneOpen: boolean;
  isCompactToolbarOpen: boolean;
  toolbarSection: ToolbarSection;
  scale: number;
  canUndo: boolean;
  canRedo: boolean;
  undoLabel: string | undefined;
  redoLabel: string | undefined;
  findReplaceOpen: boolean;
  selectedElement: PptxElement | null;
  onPatchElement?: (id: string, patch: Partial<PptxElement>) => void;
  tableEditorState?: TableCellEditorState | null;
  editTemplateMode: boolean;
  newShapeType: SupportedShapeType;
  /** The armed Freeform: Shape / Curve tool, or null. */
  activeFreeformTool?: FreeformToolKind | null;
  activeTool: DrawingTool;
  drawingColor: string;
  drawingWidth: number;
  clipboardPayload: ElementClipboardPayload | null;
  onSetMode: (mode: ViewerMode) => void;
  /**
   * PowerPoint's "From Beginning" (F5): enters the show on the show's FIRST
   * slide regardless of the currently active slide, unlike `onSetMode`
   * ('present') which enters "From Current Slide". Falls back to
   * `onSetMode('present')` when omitted.
   */
  onPresentFromBeginning?: () => void;
  onToggleSidebar: () => void;
  onToggleInspector: () => void;
  /** Opens the inspector pane and switches to the properties tab (for animation panel). */
  onOpenAnimationPanel: () => void;
  /**
   * Adds an animation to the selected element. For the three preset buckets
   * `preset` is a `PptxAnimationPreset`; for `motionPath` it is a motion-path
   * catalogue id.
   */
  onAddAnimation?: (preset: string, group: AnimationApplyGroup) => void;
  /** Removes all animations from the selected element. */
  onRemoveAnimation?: () => void;
  onCommitAnimations?: CommitRibbonAnimations;
  onToggleCompactToolbar: () => void;
  onSetToolbarSection: (section: ToolbarSection) => void;
  onZoomIn: () => void;
  onZoomOut: () => void;
  viewZoom?: RibbonViewZoom | undefined;
  onZoomToFit: () => void;
  onUndo: () => void;
  onRedo: () => void;
  onToggleFindReplace: () => void;
  onSetNewShapeType: (type: SupportedShapeType) => void;
  /** Arm (or, with null, disarm) a Freeform: Shape / Curve tool. */
  onArmFreeformTool?: (tool: FreeformToolKind | null) => void;
  onAddTextBox: () => void;
  getGraphicTarget?: ooxml_ui_pptx.RibbonInsertState['getGraphicTarget'];
  onAddShape: (type?: SupportedShapeType) => void;
  onAddTable: (rows?: number, columns?: number) => void;
  onAddChart?: (chartKind: InsertChartKind) => void;
  /** Opens the Insert Chart dialog; without it the Chart menu leaves "Insert Chart..." out. */
  onOpenChartDialog?: () => void;
  onAddSmartArt: () => void;
  onAddEquation: () => void;
  onAddActionButton: (shapeType: string) => void;
  onInsertField?: (fieldType: string, value?: string) => void;
  onOpenHeaderFooter?: () => void;
  onOpenImagePicker: () => void;
  onOpenMediaPicker: () => void;
  onSetActiveTool: (tool: DrawingTool) => void;
  onSetDrawingColor: (color: string) => void;
  onSetDrawingWidth: (width: number) => void;
  onSetEditTemplateMode: (mode: boolean) => void;
  spellCheckEnabled: boolean;
  showGrid: boolean;
  showRulers: boolean;
  /** Whether the drawing guides are painted on the canvas (View ▸ Guides). */
  showGuides: boolean;
  snapToGrid: boolean;
  snapToShape: boolean;
  onSetSpellCheckEnabled: (enabled: boolean) => void;
  onSetShowGrid: (enabled: boolean) => void;
  onSetShowRulers: (enabled: boolean) => void;
  onSetShowGuides: (enabled: boolean) => void;
  onSetSnapToGrid: (enabled: boolean) => void;
  onSetSnapToShape: (enabled: boolean) => void;
  onAddGuide: (axis: 'h' | 'v') => void;
  onAlignElements: (align: string) => void;
  onDistributeElements: (axis: string) => void;
  canDistribute: boolean;
  onCopy: () => void;
  onCut: () => void;
  onPaste: () => void;
  onFlip: (direction: 'horizontal' | 'vertical') => void;
  onMoveLayer: (direction: string) => void;
  onMoveLayerToEdge: (direction: string) => void;
  /** Combine the multi-selection into one group element. */
  onGroupElements: () => void;
  /** Dissolve the selected group back into its children. */
  onUngroupElement: () => void;
  /** Patch the selected element's shape style (outline width, fill, ...). */
  onUpdateElementStyle: (updates: Partial<ShapeStyle>) => void;
  /** How many elements the multi-select currently holds. */
  selectedCount: number;
  /** Whether every selected element allows `a:spLocks/@noGrp` grouping. */
  selectionGroupable: boolean;
  /** Open the hyperlink editor for the current selection. */
  onOpenHyperlinkDialog: () => void;
  onDuplicate: () => void;
  onDelete: () => void;
  /** Open another presentation (File ▸ Open). Hidden when not provided. */
  onOpenFile?: () => void;
  onOpenRecentFile?: (key: string) => void;
  onCreatePresentation: (templateId: string) => void;
  onExportPng: () => void;
  onExportPdf: () => void;
  onExportVideo: () => void;
  onExportGif: () => void;
  onExportJson: () => void;
  onOpenShareDialog?: () => void;
  /** File > Save (the backstage Save item): reported to host storage as `save`, not Save As. */
  onSave?: () => void;
  onSaveAsPptx: () => void;
  onSaveAsPpsx: () => void;
  onSaveAsPptm: () => void;
  onSaveAsPpt: () => void;
  hasMacros: boolean;
  onCopySlideAsImage: () => void;
  onPrint: () => void;
  onToggleShortcuts: () => void;
  onOpenSettings?: () => void;
  onRunAccessibilityCheck: () => void;
  onToggleSlideSorter: () => void;
  /**
   * View > Normal: leave whichever alternate view (slide sorter, reading,
   * outline, master) is open and return to the ordinary editing canvas.
   */
  onGoToNormalView?: () => void;
  /** Enter PowerPoint's Reading View (full window, not the fullscreen show). */
  onOpenReadingView: () => void;
  /** Enter PowerPoint's Outline view: the deck as editable indented text. */
  onOpenOutlineView: () => void;
  onUpdateTextStyle: (updates: Partial<TextStyle>) => void;
  /** Bullets / Numbering for the selected text element (shared paragraph bullet toggle). */
  onToggleBullets: (kind: 'bullet' | 'numbered') => void;
  /** Rewrite the selected text's characters (PowerPoint's Aa "Change Case" dropdown). */
  onTransformTextCase: (mode: ChangeCaseMode) => void;
  isOverflowMenuOpen: boolean;
  onSetOverflowMenuOpen: (open: boolean) => void;
  layoutOptions: PptxLayoutOption[];
  /** `layoutPath` of the active slide, marking the current gallery tile. */
  currentLayoutPath?: string;
  /** Supplies gallery artwork; without it the menus stay name-only. */
  loadLayoutPreviews?: () => Promise<PptxLayoutPreview[]>;
  /** Theme major/minor latin faces, leading the font dropdown. */
  themeFonts?: {
    heading?: string;
    body?: string;
  };
  /** Families the deck embeds, offered as their own dropdown group. */
  embeddedFontFamilies?: readonly string[];
  /** Families registered this session via File > Options > Fonts. */
  customFontFamilies?: readonly string[];
  onInsertSlideFromLayout: (path: string, name?: string) => void;
  /** Re-map the active slide onto another of its master's layouts. */
  onApplyLayout?: (path: string) => void;
  /** Insert a pre-designed starter slide from the template gallery. */
  onInsertSlideFromTemplate?: (templateId: SlideTemplateId) => void;
  /** Deck scheme map so template gallery previews show the deck theme. */
  templateScheme?: Record<string, string>;
  customShows: PptxCustomShow[];
  activeCustomShowId: string | null;
  onSetActiveCustomShowId: (id: string | null) => void;
  onCreateCustomShow: () => void;
  onRenameActiveCustomShow: () => void;
  onDeleteActiveCustomShow: () => void;
  onToggleCurrentSlideInActiveShow: () => void;
  isCurrentSlideInActiveShow: boolean;
  onToggleVersionHistory?: () => void;
  onOpenPasswordProtection?: () => void;
  onOpenDocumentProperties?: () => void;
  /** Design > Slide Size: reveal the inspector card that owns the slide size. */
  onOpenSlideSize?: () => void;
  onOpenFontEmbedding?: () => void;
  onOpenDigitalSignatures?: () => void;
  onEnterMasterView: () => void;
  onCloseMasterView: () => void;
  onEnterPresenterView?: () => void;
  onEnterRehearsalMode?: () => void;
  onToggleThemeEditor: () => void;
  isThemeEditorOpen: boolean;
  onToggleThemeGallery: () => void;
  isThemeGalleryOpen: boolean;
  onCompare?: () => void;
  onToggleComments?: (ensureOpen?: boolean) => void;
  isCommentsPanelOpen?: boolean;
  /** The phone Insert sheet (opened from the bottom bar) and how it asks to close. */
  isMobileInsertOpen?: boolean;
  onCloseMobileInsert?: () => void;
  spellCheckActive?: boolean;
  slideCommentCount?: number;
  /** Review > Comments Previous / Next / Delete: the deck's slides and how to rewrite them. */
  reviewComments?: ReviewCommentsHost;
  formatPainterActive?: boolean;
  onToggleFormatPainter?: () => void;
  canActivateFormatPainter?: boolean;
  isSelectionPaneOpen?: boolean;
  onToggleSelectionPane?: () => void;
  eyedropperActive?: boolean;
  onToggleEyedropper?: () => void;
  onOpenSetUpSlideShow?: () => void;
  /** Slide Show > Custom Slide Show: open the Custom Shows dialog. */
  onOpenCustomShows?: () => void;
  /** PowerPoint's Hide Slide toggle for the active slide (Slide Show tab). */
  onToggleHideSlide?: () => void;
  /** Whether the active slide is hidden, for Hide Slide's pressed state. */
  activeSlideHidden?: boolean;
  onOpenBroadcastDialog?: () => void;
  onToggleSubtitles?: () => void;
  showSubtitles?: boolean;
  activeSlide?: PptxSlide;
  onTransitionChange: (updates: Partial<PptxSlideTransition>) => void;
  onApplyTransitionToAll: () => void;
  /**
   * Home > Slides > Reset: re-apply the active slide's own layout, restoring
   * inherited placeholder geometry. Undeclared until now, which is why
   * `SlidesGroup` bound `undefined` and the button did nothing.
   */
  onResetSlide?: () => void;
  /** Home > Slides > Section: start a new section at the active slide. */
  onAddSection?: () => void;
  /** Home > Editing > Select > Select All (every element on the active slide). */
  onSelectAll?: () => void;
  /**
   * Slide Show > Options: what the four checkboxes read, and how a tick is
   * committed. See shared `ribbon-slide-show-options`.
   */
  presentationProperties?: PptxPresentationProperties;
  onPresentationPropertiesChange?: (updates: Partial<PptxPresentationProperties>) => void;
  /** Host-supplied list of toolbar buttons/ribbon tabs to hide. See `PowerPointViewerProps.hiddenActions`. */
  hiddenActions?: readonly ToolbarActionId[];
  /** File > Options > Advanced > "Quickly access this number of Recent Documents". */
  recentPresentationsCount?: number;
  /** Whether the AI assistant is available (the host passed the `ai` prop). */
  aiEnabled?: boolean;
  /** Whether the AI assistant panel is currently open. */
  isAiPanelOpen?: boolean;
  /** Toggle the AI assistant panel. */
  onToggleAiPanel?: () => void;
  /**
   * Run a Quick Access command beyond the dedicated Save/Undo/Redo trio, by
   * catalog id. Used for the below-ribbon strip when Options > Quick Access
   * Toolbar > position is "below" (the same handler `TitleBar` uses for its
   * own inline strip when position is "above").
   */
  onQuickCommand?: (id: string) => void;
}
interface PendingInlineEditReader {
  elementId: string;
  read: () => InlineListReadResult;
}
interface InlineEditingState {
  inlineEditingElementId: string | null;
  setInlineEditingElementId: Dispatch<SetStateAction<string | null>>;
  inlineEditingText: string;
  setInlineEditingText: (value: SetStateAction<string>, snapshot?: InlineTextEditSnapshot) => void;
  inlineEditingElementIdRef: MutableRefObject<string | null>;
  inlineEditingTextRef: MutableRefObject<string>;
  inlineEditingSnapshotRef: MutableRefObject<InlineTextEditSnapshot | undefined>;
  inlineEditingReaderRef?: MutableRefObject<PendingInlineEditReader | undefined>;
  registerInlineEditReader?: (elementId: string, read: () => InlineListReadResult) => () => void;
}
interface UsePointerHandlersInput {
  editorScale: number;
  canvasStageRef: React.RefObject<HTMLDivElement | null>;
  canvasSize: CanvasSize;
  activeSlide: PptxSlide | undefined;
  activeSlideIndex: number;
  gridSpacingPx: number;
  dragStateRef: React.MutableRefObject<DragState | null>;
  resizeStateRef: React.MutableRefObject<ResizeState | null>;
  shapeAdjustmentDragStateRef: React.MutableRefObject<ShapeAdjustmentDragState | null>;
  marqueeStateRef: React.MutableRefObject<MarqueeSelectionState | null>;
  /**
   * Set on pointer-up when a drag/resize/adjustment gesture actually moved the
   * element, so the click handler can tell a genuine "click an already-selected
   * element to edit it" apart from the trailing click a completed gesture
   * leaves behind. See {@link import('./viewer-core-state-types').ViewerCoreState.justInteractedRef}.
   */
  justInteractedRef: React.MutableRefObject<boolean>;
  /** When true, pointer commits target the per-slide template store. */
  editTemplateMode: boolean;
  snapToGrid: boolean;
  snapToShape: boolean;
  guides: Array<{
    id: string;
    axis: 'h' | 'v';
    position: number;
  }>;
  /** Template (master/layout) elements for the active slide (drag/marquee source while editing templates). */
  templateElements: PptxElement[];
  elementLookup: Map<string, PptxElement>;
  setMarqueeSelectionState: React.Dispatch<React.SetStateAction<MarqueeSelectionState | null>>;
  setSnapLines: React.Dispatch<React.SetStateAction<Array<{
    axis: string;
    position: number;
  }>>>;
  setTemplateElementsBySlideId: React.Dispatch<React.SetStateAction<Record<string, PptxElement[]>>>;
  setPointerCommitNonce: React.Dispatch<React.SetStateAction<number>>;
  effectiveSelectedIds: string[];
  applySelection: (primaryId: string | null, ids?: string[]) => void;
  clearSelection: () => void;
  updateSlides: (updater: (s: PptxSlide[]) => PptxSlide[]) => void;
  updateElementById: (id: string, updates: Partial<PptxElement>) => void;
  markDirty: () => void;
  /**
   * Collaboration live-preview channel. Drag/resize write geometry straight to
   * the DOM (no React state churn per frame), so without this remote peers saw
   * nothing until pointer-up. Optional: absent in standalone building-block
   * compositions, dormant when not collaborating.
   */
  livePatcher?: CollaborationLivePatcher;
  /**
   * Receives the canvas's move/resize gesture controller (see
   * canvas-gestures.ts) so the press handlers can start it. Optional: a
   * composition without it still arms and disarms the gesture records.
   */
  gestureRef?: React.MutableRefObject<CanvasGestures | null>;
}
interface CanvasGestures {
  /** Start the gesture armed in `dragStateRef` (move) or `resizeStateRef` (resize). */
  begin(kind: Exclude<GestureKind, 'rotate'>, id: string, pointer: PointerLike): void;
  isActive(): boolean;
  dispose(): void;
}
/**
 * Shared type for canvas interaction handler signatures.
 */
interface CanvasInteractionHandlers {
  handleElementClick: (elementId: string, e: React.MouseEvent) => void;
  handleElementDoubleClick: (elementId: string, e: React.MouseEvent) => void;
  handleElementMouseDown: (elementId: string, e: React.MouseEvent) => void;
  handleElementContextMenu: (elementId: string, e: React.MouseEvent) => void;
  handleCanvasContextMenu: (e: React.MouseEvent) => void;
  handleCanvasMouseDown: (e: React.MouseEvent) => void;
  handleResizePointerDown: (elementId: string, e: React.MouseEvent, handle: string) => void;
  handleAdjustmentPointerDown: (elementId: string, e: React.MouseEvent, descriptor: ShapeAdjustmentHandleDescriptor) => void;
  /** Commit a new rotation (degrees) for an element from the on-canvas rotate handle. */
  handleRotate: (elementId: string, rotationDeg: number) => void;
  /** Commit an inline (on-canvas) SmartArt node edit through the element-update path. */
  handleUpdateSmartArtElement: (elementId: string, updates: Partial<PptxElement>) => void;
  /** Apply a text-style toggle (Ctrl/Cmd+B/I/U) to the element being inline-edited. */
  handleFormatText: (updates: Partial<TextStyle>) => void;
  handleInlineEditCommit: () => void;
}
interface EditorHistoryInput {
  slides: PptxSlide[];
  /**
   * The logical deck (`useSlideState`), which is ahead of `slides` while an edit waits for its
   * render. With it, Undo called in the same tick as an edit undoes that edit.
   */
  slidesRef?: {
    readonly current: PptxSlide[];
  };
  sections?: PptxSection[];
  setSections?: (sections: PptxSection[]) => void;
  canvasSize: CanvasSize;
  activeSlideIndex: number;
  templateElementsBySlideId: Record<string, PptxElement[]>;
  selectedElementId: string | null;
  selectedElementIds: string[];
  editTemplateMode: boolean;
  headerFooter: PptxHeaderFooter;
  loading: boolean;
  error: string | null;
  /**
   * Undo-stack depth (File > Options > Advanced > "Maximum number of undos",
   * resolved via the shared `resolveHistoryDepth`). Defaults to the shared
   * `DEFAULT_EDITOR_HISTORY_DEPTH`.
   */
  maxHistoryEntries?: number;
  hasActivePointerInteraction: () => boolean;
  pointerCommitNonce: number;
  /**
   * Raised whenever a local edit is committed, i.e. exactly when this hook
   * learns the deck has diverged from what was last loaded or saved.
   *
   * This is what drives `state.isDirty`, and through it the status bar, the
   * host's `onDirtyChange` (the demos hang their "* filename" title marker off
   * it) and - critically - `useAutosave`, which short-circuits on a clean
   * document. Before this existed, `isDirty` was raised only by a few
   * master-view and document-property paths, so an element nudge, Home > New
   * Slide or a notes edit left the flag false and crash recovery never ran.
   */
  onDirty?: () => void;
  /**
   * The deck's theme. Its colour scheme, font scheme and name are recorded with every snapshot,
   * so a theme pick is an undo step like any other edit.
   */
  theme?: PptxTheme | undefined;
  /**
   * The slide masters. The theme part each one uses is recorded with the theme, so a theme
   * applied by path is an undo step too, and its Undo points the masters back.
   */
  slideMasters?: readonly PptxSlideMaster[] | undefined;
  /**
   * Put a recorded theme back (an undo or redo crossing a theme change). The slides come back
   * with the snapshot; the theme has to be written to the handler's theme part too, which this
   * hook cannot reach, so the theme handlers do it.
   */
  onRestoreTheme?: (theme: HistoryTheme) => void;
  setSlides: (slides: PptxSlide[]) => void;
  setCanvasSize: (size: CanvasSize) => void;
  setActiveSlideIndex: (index: number) => void;
  setTemplateElementsBySlideId: (map: Record<string, PptxElement[]>) => void;
  setSelectedElementId: (id: string | null) => void;
  setSelectedElementIds: (ids: string[]) => void;
  setEditTemplateMode: (mode: boolean) => void;
  setHeaderFooter: (hf: PptxHeaderFooter) => void;
}
interface EditorHistoryResult {
  /**
   * Commit `slides` as one undo step. Pass `nextSlideMasters` when the same commit replaces the
   * slide masters (a slide paste brings its own): the step's after state records their theme
   * parts, so the masters arriving a render later are not read as a second step.
   */
  commitSlides: (slides: PptxSlide[], label?: string, beforeSlides?: PptxSlide[], nextSlideMasters?: readonly PptxSlideMaster[]) => void;
  /**
   * Record the undo step of `commitSlides` for a caller that installs `slides` itself. Steps
   * recorded in one tick stay separate, where the tracking effect would see them as one change.
   */
  recordSlidesCommit: (slides: PptxSlide[], label?: string, beforeSlides?: PptxSlide[], nextSlideMasters?: readonly PptxSlideMaster[]) => void;
  canUndo: boolean;
  canRedo: boolean;
  undoLabel: string | undefined;
  redoLabel: string | undefined;
  handleUndo: () => void;
  handleRedo: () => void;
  resetHistory: () => void;
  /**
   * Drop the undo and redo steps that would bring back a state `reaches` matches, with the steps
   * behind them: a Slide Master view command removed a layout the package cannot get back.
   */
  forgetHistory: (reaches: (snapshot: EditorHistorySnapshot) => boolean) => void;
  /** Route Undo and Redo through a room's history while attached (returns the detach). */
  attachCollaboration: EditorHistoryController<EditorHistorySnapshot>['attachCollaboration'];
  /**
   * Pause (`true`) and resume (`false`) change tracking. A gallery hover preview swaps the
   * slides in for a moment; while tracking is held that is neither an undo step nor an edit, and
   * when the original is back the tracker sees no change.
   */
  holdTracking: (held: boolean) => void;
  markDirty: () => void;
  /**
   * A save landed and left the document clean: the deck as it is now is the baseline. Saving
   * writes the saved identity (slide numbers, relationship ids) back onto the slides, which the
   * tracker must not later report as an edit.
   */
  markSaved: () => void;
  /**
   * Run `apply` without arming the undo tracker: the edits it makes show at
   * once but are no undo step and leave the dirty flag alone, and the next
   * committed edit records the state from before them. A colour picker drag
   * applies its shades this way (shared `createLiveColorInput`), so the drag
   * is one undo step when it settles. Synchronous: only edits made inside
   * `apply` are exempt.
   */
  withoutUndoStep: (apply: () => void) => void;
  buildHistorySnapshot: (actionLabel?: string) => EditorHistorySnapshot;
}
declare function useEditorHistory(input: EditorHistoryInput): EditorHistoryResult;
/**
 * View > Slide Master routing.
 *
 * The master view paints a part that is not in `slides`, so an edit made
 * there has to be written back into the master / layout / notes / handout
 * model instead. React previously keyed a pseudo-slide on the master's
 * archive path and pushed edits into `templateElementsBySlideId`, where
 * `buildSaveSlides` looks parts up by real slide id and so never found them:
 * the change showed on screen and vanished on save.
 */
interface MasterViewRouting {
  target: MasterViewTarget | null;
  slideMasters: PptxSlideMaster[];
  notesMaster: PptxNotesMaster | undefined;
  handoutMaster: PptxHandoutMaster | undefined;
  setSlideMasters: React.Dispatch<React.SetStateAction<PptxSlideMaster[]>>;
  setNotesMaster: React.Dispatch<React.SetStateAction<PptxNotesMaster | undefined>>;
  setHandoutMaster: React.Dispatch<React.SetStateAction<PptxHandoutMaster | undefined>>;
}
interface UseElementOperationsInput {
  slides: PptxSlide[];
  activeSlide: PptxSlide | undefined;
  activeSlideIndex: number;
  selectedElement: PptxElement | null;
  selectedElementId: string | null;
  /** When true, element operations target the template store, not slide.elements. */
  editTemplateMode: boolean;
  /** Template (master/layout) elements for the active slide. */
  templateElements: PptxElement[];
  /** Set while View > Slide Master is open; routes writes to the master part. */
  masterView?: MasterViewRouting | undefined;
  history: EditorHistoryResult;
  setSlides: React.Dispatch<React.SetStateAction<PptxSlide[]>>;
  setTemplateElementsBySlideId: React.Dispatch<React.SetStateAction<Record<string, PptxElement[]>>>;
  setSelectedElementId: React.Dispatch<React.SetStateAction<string | null>>;
  setSelectedElementIds: React.Dispatch<React.SetStateAction<string[]>>;
  setInlineEditingElementId: React.Dispatch<React.SetStateAction<string | null>>;
  /**
   * The element currently being inline-edited and its uncommitted text.
   * `InlineTextEditor`'s contentEditable is uncontrolled: the DOM owns text
   * between keystrokes and blur, publishing text and a semantic snapshot for
   * supported list sessions. `selectedElement.textSegments` on the model can
   * be stale relative to what's on screen while the user is still typing.
   * A toolbar style click (Bold, etc.) doesn't blur first (see the toolbar
   * buttons' `onMouseDown` + `preventDefault`), so it can land while that gap
   * exists. `updateSelectedTextStyle`/`updateSelectedTextCase` reconcile
   * against these before touching segments, so a style change always applies
   * to what the user actually sees, not stale pre-keystroke content.
   */
  inlineEditingElementId: string | null;
  inlineEditingText: string;
  inlineEditingSnapshotRef?: React.MutableRefObject<InlineTextEditSnapshot | undefined>;
  /**
   * Host `listConversionScope`: how far a bare caret's Bullets / Numbering reach.
   * Unset keeps the shared default, `'paragraph'` (PowerPoint behaviour).
   */
  listConversionScope?: ListConversionScope | undefined;
  setContextMenuState: React.Dispatch<React.SetStateAction<ElementContextMenuState | null>>;
}
interface ElementOperations {
  applySelection: (primaryId: string | null, ids?: string[]) => void;
  clearSelection: () => void;
  updateElementById: (elementId: string, updates: Partial<PptxElement>) => void;
  /** Several element patches in one write (a multi-selection edit). */
  updateElementsById: (entries: readonly {
    readonly id: string;
    readonly patch: Partial<PptxElement>;
  }[]) => void;
  updateSelectedElement: (updates: Partial<PptxElement>) => void;
  updateSelectedShapeStyle: (updates: Partial<ShapeStyle>) => void;
  updateSelectedTextStyle: (updates: Partial<TextStyle>) => void;
  /** Toggle the selected paragraphs, or every paragraph without a text selection. */
  toggleSelectedBullets: (kind: 'bullet' | 'numbered') => void;
  /** Rewrite the selected text's characters (PowerPoint's Aa "Change Case" dropdown). */
  updateSelectedTextCase: (mode: ChangeCaseMode) => void;
  updateSlides: (updater: (s: PptxSlide[]) => PptxSlide[]) => void;
  /**
   * The element list currently being edited: the template store for the active
   * slide while edit-template mode is on, otherwise the active slide's elements.
   */
  activeElements: PptxElement[];
  /**
   * Replace the active element list (template store or slide.elements depending
   * on edit-template mode). Does not mark the document dirty; callers do.
   */
  updateActiveElements: (updater: (els: PptxElement[]) => PptxElement[]) => void;
  serializeSlides: () => Promise<Uint8Array | null>;
}
declare function useElementOperations(input: UseElementOperationsInput): ElementOperations;
interface UseCanvasInteractionsInput {
  mode: ViewerMode;
  canEdit: boolean;
  canvasSize: CanvasSize;
  activeSlideIndex: number;
  selectedElementId: string | null;
  selectedElementIds: string[];
  selectedElementIdSet: Set<string>;
  inlineEditingElementId: string | null;
  effectiveSelectedIds: string[];
  elementLookup: Map<string, PptxElement>;
  /**
   * The active slide's top-level elements, for selecting inside a group
   * (shared `group-drill`): a click on a selected group selects the member under
   * the pointer. Omitted, a group always selects as one.
   */
  slideElements?: readonly PptxElement[];
  activeTool: string;
  editTemplateMode: boolean;
  editorScale: number;
  canvasStageRef: React.RefObject<HTMLDivElement | null>;
  dragStateRef: React.MutableRefObject<DragState | null>;
  resizeStateRef: React.MutableRefObject<ResizeState | null>;
  shapeAdjustmentDragStateRef: React.MutableRefObject<ShapeAdjustmentDragState | null>;
  marqueeStateRef: React.MutableRefObject<MarqueeSelectionState | null>;
  /**
   * Set by `processPointerUp` when a drag/resize/adjustment gesture just moved
   * the element; consumed here to tell that gesture's trailing click apart from
   * a genuine second click on an already-selected element. See
   * `ViewerCoreState.justInteractedRef`.
   */
  justInteractedRef: React.MutableRefObject<boolean>;
  /** The move/resize gesture controller a press starts (set by `usePointerHandlers`). */
  gestureRef?: React.MutableRefObject<CanvasGestures | null>;
  setInlineEditingElementId: React.Dispatch<React.SetStateAction<string | null>>;
  setInlineEditingText: React.Dispatch<React.SetStateAction<string>>;
  setContextMenuState: React.Dispatch<React.SetStateAction<ElementContextMenuState | null>>;
  setCanvasContextMenuState: React.Dispatch<React.SetStateAction<CanvasContextMenuState | null>>;
  setMarqueeSelectionState: React.Dispatch<React.SetStateAction<MarqueeSelectionState | null>>;
  setSnapLines: React.Dispatch<React.SetStateAction<Array<{
    axis: string;
    position: number;
  }>>>;
  inlineEditingText: string;
  inlineEditingTextRef?: React.MutableRefObject<string>;
  inlineEditingSnapshotRef?: React.MutableRefObject<InlineTextEditSnapshot | undefined>;
  inlineEditingReaderRef?: React.MutableRefObject<PendingInlineEditReader | undefined>;
  ops: ElementOperations;
  history: EditorHistoryResult;
  presentationHandleAction: (action: Record<string, unknown>) => void;
  setEditingEquationOmml: (omml: Record<string, unknown> | null) => void;
  setIsEquationDialogOpen: (open: boolean) => void;
  /** Bumped after a committed on-canvas edit so the history hook snapshots it. */
  setPointerCommitNonce?: React.Dispatch<React.SetStateAction<number>>;
  /**
   * Optional transform run over typed text when an inline edit commits
   * (AutoCorrect, Options > Proofing). Applied only to user-typed commits,
   * never to programmatic segment remaps.
   */
  transformCommittedText?: (text: string, previous?: string) => string;
}
declare function useCanvasInteractions(input: UseCanvasInteractionsInput): CanvasInteractionHandlers;
interface UseCommentsInput {
  slides: PptxSlide[];
  activeSlideIndex: number;
  canEdit: boolean;
  userName?: string;
  selectedElementId?: string | null;
  onUpdateSlides: (updater: (slides: PptxSlide[]) => PptxSlide[]) => void;
  onMarkDirty: () => void;
}
interface UseCommentsResult {
  commentDraftBySlideId: Record<string, string>;
  editingCommentIdBySlideId: Record<string, string | null>;
  commentEditDraftByCommentId: Record<string, string>;
  replyingToCommentId: string | null;
  replyDraftByCommentId: Record<string, string>;
  /** `@`-mentions accumulated on the new-comment draft for the active slide. */
  commentDraftMentionsBySlideId: Record<string, PptxCommentMention[]>;
  /** `@`-mentions accumulated on each reply draft, keyed by parent comment id. */
  replyDraftMentionsByCommentId: Record<string, PptxCommentMention[]>;
  /**
   * `mentions` is passed through unchanged on a plain text edit (only
   * accepting a typeahead suggestion updates it); omitting it keeps
   * whatever was accumulated so far.
   */
  handleCommentDraftChange: (slideId: string, draft: string, mentions?: PptxCommentMention[]) => void;
  handleAddSlideComment: (slideIndex: number) => void;
  handleDeleteSlideComment: (slideIndex: number, commentId: string) => void;
  handleStartCommentEdit: (slideId: string, commentId: string) => void;
  handleCancelCommentEdit: (slideId: string) => void;
  handleSaveCommentEdit: (slideIndex: number, commentId: string) => void;
  handleSetCommentEditDraft: (commentId: string, draft: string) => void;
  handleToggleCommentResolved: (slideIndex: number, commentId: string) => void;
  handleStartReply: (slideIndex: number, commentId: string) => void;
  handleCancelReply: () => void;
  handleReplyDraftChange: (commentId: string, draft: string, mentions?: PptxCommentMention[]) => void;
  handleSubmitReply: (slideIndex: number, commentId: string) => void;
}
/**
 * The comments panel's state for React: the shared `createCommentsPanelController` read through
 * `useController`, mapped onto the handler names the inspector's comment components take.
 * Drafts, edits and reply composers live in the controller, per slide; the commands commit
 * through the viewer's `onUpdateSlides` and mark the document dirty.
 */
declare function useComments(input: UseCommentsInput): UseCommentsResult;
interface UseElementManipulationInput {
  activeSlide: PptxSlide | undefined;
  activeSlideIndex: number;
  selectedElement: PptxElement | null;
  effectiveSelectedIds: string[];
  selectedElements: PptxElement[];
  selectedElementIdSet: Set<string>;
  elementLookup: Map<string, PptxElement>;
  editTemplateMode: boolean;
  /** Slide bounds in px; a lone element aligns against these (Align to Slide). */
  canvasSize?: {
    width: number;
    height: number;
  };
  clipboardPayload: {
    element: PptxElement;
    isTemplate: boolean;
  } | null;
  setClipboardPayload: React.Dispatch<React.SetStateAction<{
    element: PptxElement;
    isTemplate: boolean;
  } | null>>;
  setSelectedElementIds: React.Dispatch<React.SetStateAction<string[]>>;
  setIsInspectorPaneOpen: React.Dispatch<React.SetStateAction<boolean>>;
  setSidebarPanelMode: React.Dispatch<React.SetStateAction<string>>;
  /** Format pane launches (Format Shape, Size and Position, Edit Alt Text). */
  formatPane: FormatPaneController;
  ops: ElementOperations;
  history: EditorHistoryResult;
  onOpenHyperlinkDialog: () => void;
  /**
   * Enter inline text edit for `elementId`, same as double-clicking it.
   * Wired to `canvasHandlers.handleElementDoubleClick`; omitted (never) in
   * production, only in tests that do not exercise "Edit Text".
   */
  onEditText?: (elementId: string) => void;
  /** Enter Edit Points mode on `elementId` (context menu "Edit Points"). */
  onEditPoints?: (elementId: string) => void;
  /**
   * Rasterise `elementId`'s own DOM node and download it as PNG ("Save as
   * Picture"). Lives outside this hook because it needs the binding's
   * `html2canvasFallback` driver and a DOM lookup, neither of which this
   * hook otherwise touches.
   */
  onSaveElementAsPicture?: (elementId: string) => void;
  /**
   * Notified with the freshly-inserted clone after an ordinary paste, so the
   * Paste Options mini-toolbar (`usePasteSpecial`) has something to reformat.
   * Not called for Duplicate: PowerPoint's toolbar only follows a paste.
   */
  onPasted?: (element: PptxElement) => void;
}
interface ElementManipulationHandlers {
  handleCopy: () => void;
  handleCut: () => void;
  handlePaste: () => void;
  handleDuplicate: () => void;
  handleGroupElements: () => void;
  handleUngroupElement: () => void;
  handleDelete: () => void;
  handleFlip: (direction: 'horizontal' | 'vertical') => void;
  handleAlignElements: (align: string) => void;
  handleDistributeElements: (axis: string) => void;
  canDistribute: boolean;
  /** Whether every currently selected element allows `a:spLocks/@noGrp` grouping. */
  selectionGroupable: boolean;
  handleMoveLayer: (direction: string) => void;
  handleMoveLayerToEdge: (direction: string) => void;
  handleMergeShapes: (operation: MergeShapeOperation) => void;
  canMergeShapes: boolean;
  handleContextMenuAction: (action: ElementContextMenuAction) => void;
}
interface ClipboardHandlers {
  handleCopy: () => void;
  handleCut: () => void;
  handlePaste: () => void;
  handleDuplicate: () => void;
  handleDelete: () => void;
}
interface GroupAlignLayerHandlers {
  handleGroupElements: () => void;
  handleUngroupElement: () => void;
  handleFlip: (direction: 'horizontal' | 'vertical') => void;
  handleAlignElements: (align: string) => void;
  handleDistributeElements: (axis: string) => void;
  canDistribute: boolean;
  /** Whether every currently selected element allows `a:spLocks/@noGrp` grouping. */
  selectionGroupable: boolean;
  handleMoveLayer: (direction: string) => void;
  handleMoveLayerToEdge: (direction: string) => void;
  handleMergeShapes: (operation: MergeShapeOperation) => void;
  canMergeShapes: boolean;
}
declare function useElementManipulation(input: UseElementManipulationInput): ElementManipulationHandlers;
interface UseFindReplaceInput {
  slides: PptxSlide[];
  mode: string;
  /**
   * Go to a match's slide and select its element there (null for a speaker-notes match), in one
   * step: the viewer's `showSlideSelection`, which keeps the selection across the slide change.
   */
  onShowMatch: (slideIndex: number, elementId: string | null) => void;
  onUpdateSlides: (updater: (slides: PptxSlide[]) => PptxSlide[]) => void;
  onMarkDirty: () => void;
  /** Host keyboard customisation (disabled / remapped Find shortcuts). */
  keyboard?: ResolvedKeyboardCustomization;
}
interface UseFindReplaceResult {
  findReplaceOpen: boolean;
  setFindReplaceOpen: (open: boolean) => void;
  findQuery: string;
  setFindQuery: (query: string) => void;
  replaceQuery: string;
  setReplaceQuery: (query: string) => void;
  findMatchCase: boolean;
  findIncludeNotes: boolean;
  findIncludeChartTitles: boolean;
  findIncludeChartData: boolean;
  setFindIncludeChartTitles: (value: boolean) => void;
  setFindIncludeChartData: (value: boolean) => void;
  setFindIncludeNotes: (value: boolean) => void;
  setFindMatchCase: (matchCase: boolean) => void;
  findResults: readonly FindResult[];
  findResultIndex: number;
  performFind: () => void;
  navigateFindResult: (direction: 1 | -1) => void;
  handleReplace: () => void;
  handleReplaceAll: () => void;
}
declare function useFindReplace({ slides, mode, onShowMatch, onUpdateSlides, onMarkDirty, keyboard }: UseFindReplaceInput): UseFindReplaceResult;
interface UseInsertElementsInput {
  activeSlide: PptxSlide | undefined;
  activeSlideIndex: number;
  canvasSize: CanvasSize;
  newShapeType: SupportedShapeType;
  selectedElements: PptxElement[];
  ops: ElementOperations;
  history: EditorHistoryResult;
  enterInlineEdit?: (id: string) => void;
}
interface InsertElementHandlers {
  imagePaste?: CanvasImagePasteHandlers;
  addElement: (element: PptxElement) => void;
  handleAddTextBox: (bounds?: TextBoxBounds) => void;
  handleAddShape: (type?: SupportedShapeType) => void;
  handleAddTable: (rows?: number, columns?: number) => void;
  handleAddChart: (chartKind: InsertChartKind, options?: InsertChartOptions) => void;
  handleInsertSmartArt: (layout: SmartArtLayout, defaultItems: string[]) => void;
  handleInsertEquation: (omml: Record<string, unknown>) => void;
  handleUpdateEquation: (omml: Record<string, unknown>) => void;
  handleHyperlinkConfirm: (data: HyperlinkEditData) => void;
  applyHyperlink: (data: HyperlinkEditData) => BuildingBlockResult;
  removeHyperlink: () => BuildingBlockResult;
  handleInsertField: (fieldType: string, value?: string) => void;
  handleAddActionButton: (shapeType: string) => void;
  handleAddInkElement: (ink: InkPptxElement) => void;
  handleAddFreeformShape: (shape: ShapePptxElement) => void;
  handleEraseInkElement: (elementId: string) => void;
  handleImageFileChange: (e: React.ChangeEvent<HTMLInputElement>) => void;
  handleMediaFileChange: (e: React.ChangeEvent<HTMLInputElement>) => void;
  insertMediaFile: (file: File, shouldInsert?: () => boolean) => Promise<BuildingBlockResult>;
}
declare function useInsertElements(input: UseInsertElementsInput): InsertElementHandlers;
/** The pasted element the "Paste Options" toolbar is currently anchored to. */
interface PasteOptionsToolbarState {
  elementId: string;
  /** The pristine "Keep Source Formatting" clone every choice re-derives from. */
  sourceClone: PptxElement;
}
interface UsePasteSpecialResult {
  isPasteSpecialDialogOpen: boolean;
  openPasteSpecialDialog: () => void;
  closePasteSpecialDialog: () => void;
  /** Ctrl+Alt+V / dialog OK: paste the clipboard element in the chosen format. */
  pasteWithFormat: (format: PasteSpecialFormat) => Promise<void>;
  /** The Paste Options toolbar shown right after an ordinary Ctrl+V paste. */
  pasteOptionsToolbar: PasteOptionsToolbarState | null;
  /** Record an ordinary paste's result so the toolbar has something to reformat. */
  notePastedElement: (element: PptxElement) => void;
  /** Re-derive the pasted element in `format` from the frozen source clone. */
  reformatPastedElement: (format: PasteSpecialFormat) => Promise<void>;
  dismissPasteOptionsToolbar: () => void;
}
/**
 * useCustomShowRunner: the runtime side of `ppaction://customshow?id=<id>[&return=true]`.
 *
 * Switches the running show to a named custom show, and (when the action
 * carried PowerPoint's "Resume last slide viewed after showing this custom
 * show" flag) remembers where to come back to: the previously active show
 * and the slide the presenter was on. `tryReturnFromCustomShow` is the other
 * half - called wherever the show would otherwise end (advance past the sub
 * show's last slide); it restores the origin instead of ending, and reports
 * whether it did so.
 *
 * The actual decision logic ({@link createCustomShowRunner}) is a plain
 * factory with no React imports, so it is unit-tested directly; the hook is
 * only a stable-identity wrapper that always reads the latest props via a ref
 * (the same pattern `useKeyboardShortcuts` uses), so callers can hold onto
 * the returned runner across renders.
 *
 * @module presentation-mode/useCustomShowRunner
 */
interface CustomShowDescriptor {
  id: string;
  slideRIds: string[];
}
/**
 * How a forward/backward slide advance was requested.
 *
 * - `'click'`: a click/tap on the slide surface (PowerPoint's "On Mouse Click"
 *   advance). This is the only trigger governed by `advanceOnClick`.
 * - `'explicit'`: keyboard, navigation buttons, action triggers, and timed
 *   auto-advance. These always navigate regardless of `advanceOnClick`, matching
 *   PowerPoint (arrow keys / Next always work even when click-advance is off).
 */
type SlideAdvanceTrigger = 'click' | 'explicit';
/**
 * State describing the transition overlay that plays while advancing into a
 * slide that carries a `p:transition`. The outgoing slide is snapshotted into
 * an animated overlay layer while the incoming slide renders underneath on the
 * main stage; the overlay tears down once `durationMs` elapses.
 */
interface PresentationTransitionOverlayState {
  /** Index of the leaving slide, rendered (animated) in the overlay layer. */
  outgoingSlideIndex: number;
  /** Index of the arriving slide, already live on the main stage. */
  incomingSlideIndex: number;
  /** The incoming slide's transition definition (drives the CSS animation). */
  transition: PptxSlideTransition;
  /** Resolved transition duration (ms). */
  durationMs: number;
}
interface UsePresentationModeInput {
  mode: ViewerMode;
  slides: PptxSlide[];
  /**
   * Master/layout shapes the presentation stage paints beneath each slide,
   * by slide id. Their count is the z-index the stage gives a slide's first
   * element, which a morph's stacking-order journeys must be written in.
   */
  templateElementsBySlideId?: Record<string, PptxElement[]>;
  visibleSlideIndexes: number[];
  /**
   * The slide canvas size (px), in the same unit the elements' own
   * `x`/`y`/`width`/`height` are authored in. Threaded to `useAnimationPlayback`
   * so a `p:anim` formula that needs the animated shape's real box (e.g. Grow
   * And Turn's `-#ppt_w/2` fly-in) can be resolved instead of falling back.
   */
  canvasSize?: {
    width: number;
    height: number;
  };
  /** The deck's resolved theme colour map, for a scheme-colour (`a:schemeClr`) animation stop. */
  themeColorMap?: Readonly<Record<string, string>>;
  /**
   * `viewerOptions.advanced.pixelateMosaicAnimation`. `true` plays the
   * blocky mosaic reveal for `p:animEffect/@filter="pixelate"`; omitted or
   * `false` (the default, matching PowerPoint's own behaviour) snaps the
   * element to its end state. See `resolveFilterEffect`'s doc in
   * `pptx-viewer-shared`'s `animation-filter-effects.ts`.
   */
  pixelateMosaicAnimation?: boolean;
  activeSlideIndex: number;
  containerRef: React.RefObject<HTMLElement | null>;
  /** Raw PPTX bytes: forwarded to audience window for content sharing. */
  content?: ArrayBuffer | Uint8Array | null;
  onSetMode: (mode: ViewerMode) => void;
  onSetActiveSlideIndex: (index: number) => void;
  /**
   * Play a sound file for an action/transition. When `options.loop` is true the
   * audio repeats until the next animation sound plays or the show exits
   * (used for transition sounds flagged with `soundLoop`).
   */
  onPlayActionSound?: (soundPath: string, options?: {
    loop?: boolean;
  }) => void;
  /**
   * Stop the currently-playing action/transition sound (`p:sndAc/p:endSnd`,
   * PowerPoint's transition "Stop Previous Sound").
   */
  onStopActionSound?: () => void;
  /** Select a pointer tool (Ctrl+L laser, Ctrl+P pen, Ctrl+A arrow, Ctrl+E eraser). */
  onSetPointerTool?: (tool: PresentationPointerTool | 'arrow') => void;
  /** Erase the current slide's ink annotations (E). */
  onEraseAnnotations?: () => void;
  /** Show or hide ink markup (Ctrl+M). */
  onToggleInkMarkup?: () => void;
  /** Show or hide the slide-show chrome (Ctrl+H). */
  onToggleToolbar?: () => void;
  /** Open the All Slides navigator (Ctrl+S). */
  onShowAllSlides?: () => void;
  /** Show or hide live captions (PowerPoint's bare J). */
  onToggleSubtitles?: () => void;
  /** Called to persist rehearsal timings into slide transitions. */
  onSaveRehearsalTimings?: (timings: Record<number, number>) => void;
  /** Whether to loop continuously (kiosk or explicit loop setting). */
  loopContinuously?: boolean;
  /** Whether to play animations during the slide show (false = skip all animations). */
  showWithAnimation?: boolean;
  /** Whether to use rehearsed auto-advance timings (false = manual advance only). */
  useTimings?: boolean;
  /**
   * Options > Advanced > "End with black slide". When true (PowerPoint's
   * default), advancing past the last slide shows a black end-of-show
   * screen; the next advance (or a click on it) exits. When false,
   * advancing past the last slide exits the show directly.
   */
  endWithBlackSlide?: boolean;
  /** Custom shows defined in the presentation, for `ppaction://customshow`. */
  customShows?: CustomShowDescriptor[];
  /** The custom show currently driving the show order, if any. */
  activeCustomShowId?: string | null;
  /** Switch the active custom show (does not itself navigate). */
  onSetActiveCustomShowId?: (id: string | null) => void;
  /**
   * Push a `ppaction://program` ("Run program") notice onto the running
   * show's toast stack, naming the command PowerPoint would have run since
   * a browser cannot launch it. Fire-and-forget: the click still counts as
   * handled regardless of whether this is wired up.
   */
  onAddRunProgramNotice?: (notice: RunProgramNotice) => void;
  /** The host's own audience-window hand-off (`presenterSession` prop); read once on mount. */
  presenterSession?: PptxPresenterSessionOptions;
  /** The deck could not be handed to the audience window, which was closed. */
  onPresenterSessionError?: (error: PresenterSessionHandoffError) => void;
}
interface UsePresentationModeResult {
  presentationSlideIndex: number;
  setPresentationSlideIndex: (index: number) => void;
  presentationSlideVisible: boolean;
  /** Active slide-transition overlay, or `null` when no transition is playing. */
  transitionOverlay: PresentationTransitionOverlayState | null;
  /** Tear down the transition overlay once its animation completes. */
  handleTransitionOverlayComplete: () => void;
  /**
   * Render plan for an active Morph transition, or `undefined` for every
   * other transition type. Its `incomingAnimations` are already merged into
   * `presentationElementStates` (and its keyframes into
   * `presentationKeyframesCss`); the overlay consumes `outgoingElements` to
   * fade out the shapes the arriving slide does not have.
   */
  morphPlan: MorphTransitionPlan | undefined;
  presentationAnimations: PresentationAnimationRuntime[];
  presentationElementStates: Map<string, ElementAnimationState>;
  presentationKeyframesCss: string;
  clearPresentationTimers: () => void;
  runPresentationEntranceAnimations: (slideIndex: number) => void;
  /** The timed advance of the slide on screen; `undefined` when it has no timing to pause. */
  autoAdvanceState: ShowAutoAdvanceState | undefined;
  /** Pause or resume the timed advance. */
  toggleAutoAdvance: () => void;
  /** True while the black "End of slide show" screen is displayed. */
  endOfShowVisible: boolean;
  /** Whether the All Slides navigator (Ctrl+S) is open during the show. */
  allSlidesOpen: boolean;
  openAllSlides: () => void;
  closeAllSlides: () => void;
  movePresentationSlide: (direction: 1 | -1, trigger?: SlideAdvanceTrigger) => void;
  navigateToSlide: (slideIndex: number, transitionOverride?: PptxSlideTransition) => void;
  /** `elementId` is the clicked element, for the verbs that act on it (`playMedia`, `oleVerb`). */
  handlePresentationAction: (action: PptxAction, elementId?: string) => void;
  /**
   * Handle a shape click in presentation mode. If the shape is an interactive
   * trigger, play its animation sequence. Returns `true` if handled.
   */
  handleInteractiveShapeClick: (shapeId: string) => boolean;
  /** Set of shape IDs that are interactive sequence triggers on the current slide. */
  interactiveTriggerShapeIds: ReadonlySet<string>;
  /** Set of shape IDs that are hover animation triggers on the current slide. */
  hoverTriggerShapeIds: ReadonlySet<string>;
  /** Handle hover start on a shape. If the shape has a hover sequence, play it. Returns `true` if handled. */
  handleHoverStart: (shapeId: string) => boolean;
  /** Handle hover end on a shape. Resets the hover sequence for replay. */
  handleHoverEnd: (shapeId: string) => void;
  /** Must be called from a user-gesture handler (click) to satisfy browser fullscreen policy. */
  enterPresentMode: () => void;
  /**
   * "From Beginning" / F5: enters the show on the FIRST slide the show
   * order visits (`firstShowSlideIndex`), regardless of the editor's
   * current active slide. Also a user-gesture handler.
   */
  enterPresentModeFromBeginning: () => void;
  /** Whether presenter view (split-screen with notes) is active instead of fullscreen. */
  presenterMode: boolean;
  /** Enter presenter view mode (no fullscreen, shows notes panel). */
  enterPresenterView: () => void;
  /** Toggle between fullscreen and presenter view during presentation. */
  togglePresenterView: () => void;
  /** Timestamp (ms) when the presentation started: used for elapsed timer. */
  presentationStartTime: number | null;
  /** Whether the current presentation session is in rehearse-timings mode. */
  rehearsing: boolean;
  /** Enter rehearse-timings mode (fullscreen presentation + timing HUD). */
  enterRehearsalMode: () => void;
  /** Recorded timings in ms, keyed by slide index. Populated during rehearsal. */
  recordedTimings: Readonly<Record<number, number>>;
  /** Time on the current slide during a rehearsal, paused time excluded. */
  rehearsalSlideElapsedMs: number;
  /** Time since the rehearsal started, paused time excluded. */
  rehearsalTotalElapsedMs: number;
  /** Whether the rehearsal summary dialog should be shown. */
  showRehearsalSummary: boolean;
  /** Dismiss the rehearsal summary (discard timings). */
  dismissRehearsalSummary: () => void;
  /** Save recorded timings into each slide's transition.advanceAfterMs. */
  saveRehearsalTimings: () => void;
  /** Whether rehearsal timer is paused. */
  rehearsalPaused: boolean;
  /** Toggle the rehearsal timer pause state. */
  toggleRehearsalPause: () => void;
  /**
   * Handle a zoom element (or Summary Zoom tile) click in presentation mode:
   * navigates to the target, applying its own `zmPr/@transitionDur`, and (when
   * `returnToParent` is set) arms an automatic return once the show reaches
   * the end of the target's range. See `useZoomNavigation` / `useSlideNavigation`.
   */
  handleZoomClick: (target: ZoomNavigationTarget, returnSlideIndex: number) => void;
  /** Clear a pending "return to zoom" excursion (e.g. when presentation mode ends). */
  clearZoomReturn: () => void;
  /** Open the audience display in a separate browser window. Returns `true` if successful. */
  openAudienceWindow: () => boolean;
  /** Close the audience display window. */
  closeAudienceWindow: () => void;
  /** Whether the audience window is currently open. */
  isAudienceWindowOpen: () => boolean;
  /** Send a slide index to the audience window explicitly. */
  syncSlideToAudience: (slideIndex: number) => void;
  syncStateToAudience: (snapshot: PresentationSnapshot) => void;
  presenterSnapshot: PresentationSnapshot;
  setPresenterBlackout: (blackout: PresentationSnapshot['blackout']) => void;
  togglePresenterTimer: () => void;
  resetPresenterTimer: () => void;
  stepPresenterZoom: (direction: 1 | -1) => void;
  resetPresenterZoom: () => void;
  setPresenterCaption: (caption: string) => void;
  setPresenterSubtitlesVisible: (visible: boolean) => void;
  updatePresenterSnapshot: (patch: Partial<PresentationSnapshot>) => void;
  swapPresenterDisplays: () => Promise<boolean>;
}
declare function usePresentationMode(input: UsePresentationModeInput): UsePresentationModeResult;
interface UseSectionOperationsInput {
  sections: PptxSection[];
  setSections: React.Dispatch<React.SetStateAction<PptxSection[]>>;
  slides: PptxSlide[];
  setSlides: React.Dispatch<React.SetStateAction<PptxSlide[]>>;
  markDirty: () => void;
}
interface SectionOperations {
  addSection: (name: string, afterSlideIndex: number) => void;
  renameSection: (sectionId: string, newName: string) => void;
  deleteSection: (sectionId: string) => void;
  moveSectionUp: (sectionId: string) => void;
  moveSectionDown: (sectionId: string) => void;
  moveSlidesToSection: (slideIndexes: number[], targetSectionId: string) => void;
  /**
   * Flip `section.collapsed`, the `p14:section/@collapsed` flag core already
   * round-trips. React alone kept collapse in component-local state, so the
   * one binding that could not persist a collapsed section was this one.
   */
  toggleSectionCollapse: (sectionId: string) => void;
}
declare function useSectionOperations(input: UseSectionOperationsInput): SectionOperations;
interface UseSlideManagementInput {
  slides: PptxSlide[];
  activeSlide: PptxSlide | undefined;
  activeSlideIndex: number;
  setActiveSlideIndex: React$1.Dispatch<React$1.SetStateAction<number>>;
  ops: ElementOperations;
  history: EditorHistoryResult;
  /** Ref to the loaded PPTX handler; `current` is null before initial load. */
  handlerRef?: React$1.RefObject<PptxHandler | null> | React$1.MutableRefObject<PptxHandler | null>;
  /** Canvas size in px, used to scale inserted template slides. */
  canvasSize?: {
    width: number;
    height: number;
  };
  /** Loaded deck theme; template slides resolve scheme colours against it. */
  theme?: PptxTheme;
  /** Store for inherited layout/master artwork, keyed by slide id. */
  setTemplateElementsBySlideId?: React$1.Dispatch<React$1.SetStateAction<Record<string, PptxElement[]>>>;
}
interface SlideManagementHandlers {
  handleAddSlide: () => void;
  handleAddSlideAfter: (afterIndex: number) => void;
  handleMoveSlide: (fromIndex: number, toIndex: number) => void;
  handleSlideContextMenu: (e: React$1.MouseEvent, index: number) => void;
  handleDeleteSlides: (indexes: number[]) => void;
  handleDuplicateSlides: (indexes: number[]) => void;
  handlePasteSlides: (request: SlidePasteRequest) => void;
  handleToggleHideSlides: (indexes: number[]) => void;
  handleInsertSlideFromLayout: (layoutPath: string, layoutName?: string) => void;
  handleInsertSlideFromTemplate: (templateId: SlideTemplateId) => void;
}
declare function useSlideManagement(input: UseSlideManagementInput): SlideManagementHandlers;
interface UseTableOperationsInput {
  selectedElement: PptxElement | null;
  tableEditorState: TableCellEditorState | null;
  elementLookup: Map<string, PptxElement>;
  setTableEditorState: Dispatch<SetStateAction<TableCellEditorState | null>>;
  ops: ElementOperations;
  history: EditorHistoryResult;
  /** AutoCorrect transform applied to committed table-cell text edits. */
  transformCommittedText?: (text: string, previous?: string) => string;
}
interface TableStructHandlers {
  handleCommitCellEdit: (elementId: string, rowIndex: number, colIndex: number, text: string) => void;
  handleUpdateCellTextStyle: (styleUpdates: Record<string, unknown>) => void;
  handleTransformCellTextCase: (mode: ChangeCaseMode) => void;
  handleResizeTableColumns: (elementId: string, newWidths: number[]) => void;
  handleResizeTableRow: (elementId: string, rowIndex: number, newHeight: number) => void;
  handleInsertTableRow: (position: 'above' | 'below') => void;
  handleDeleteTableRow: () => void;
  handleInsertTableColumn: (position: 'left' | 'right') => void;
  handleDeleteTableColumn: () => void;
}
interface TableMergeHandlers {
  handleMergeCellRight: () => void;
  handleMergeCellDown: () => void;
  handleMergeSelectedCells: () => void;
  handleSplitCell: () => void;
}
type TableOperationHandlers = TableStructHandlers & TableMergeHandlers;
declare function useTableOperations(input: UseTableOperationsInput): TableOperationHandlers;
/**
 * Input dependencies required by the {@link useViewerDialogs} hook.
 *
 * Collects references to core state, setters, and the editor history
 * so the hook can manage dialog visibility, master view transitions,
 * guide creation, custom show CRUD, and accessibility checking.
 */
interface UseViewerDialogsInput {
  /** Current viewer mode (edit, view, present, master). */
  mode: ViewerMode;
  /** All slides in the presentation. */
  slides: PptxSlide[];
  /** The currently active slide, or undefined. */
  activeSlide: PptxSlide | undefined;
  /** Zero-based index of the active slide. */
  activeSlideIndex: number;
  /** Slide canvas dimensions (used for guide positioning). */
  canvasSize: CanvasSize;
  /** Ref to the container element (used for viewport width detection). */
  containerRef: React.RefObject<HTMLDivElement | null>;
  /** Custom shows defined in the presentation. */
  customShows: Array<{
    id: string;
    name: string;
    slideRIds: string[];
  }>;
  /** ID of the currently active custom show. */
  activeCustomShowId: string | null;
  /** Setter for custom shows. */
  setCustomShows: React.Dispatch<React.SetStateAction<Array<{
    id: string;
    name: string;
    slideRIds: string[];
  }>>>;
  /** Setter for the deck slides (removing a custom show clears jumps into it). */
  setSlides: React.Dispatch<React.SetStateAction<PptxSlide[]>>;
  /** Setter for the active custom show id. */
  setActiveCustomShowId: React.Dispatch<React.SetStateAction<string | null>>;
  /** Setter for the slide guides array. */
  setGuides: React.Dispatch<React.SetStateAction<Array<{
    id: string;
    axis: 'h' | 'v';
    position: number;
  }>>>;
  /** Setter for presentation-level properties. */
  setPresentationProperties: React.Dispatch<React.SetStateAction<PptxPresentationProperties>>;
  /** Setter for accessibility issue results. */
  setAccessibilityIssues: React.Dispatch<React.SetStateAction<Array<{
    slideIndex: number;
    elementId: string;
    severity: 'error' | 'warning' | 'info';
    message: string;
  }>>>;
  /** Setter to open/close the accessibility panel. */
  setIsAccessibilityPanelOpen: React.Dispatch<React.SetStateAction<boolean>>;
  /** Setter for the viewer mode. */
  setMode: React.Dispatch<React.SetStateAction<ViewerMode>>;
  /** Setter for the pre-master-view mode (used to restore on close). */
  setPreMasterMode: React.Dispatch<React.SetStateAction<ViewerMode>>;
  /** Setter for the active master index. */
  setActiveMasterIndex: React.Dispatch<React.SetStateAction<number>>;
  /** Setter for the active layout index within a master. */
  setActiveLayoutIndex: React.Dispatch<React.SetStateAction<number | null>>;
  /** Setter for the primary selected element id. */
  setSelectedElementId: React.Dispatch<React.SetStateAction<string | null>>;
  /** Setter for the multi-selection element ids. */
  setSelectedElementIds: React.Dispatch<React.SetStateAction<string[]>>;
  /** The mode the viewer was in before entering master view. */
  preMasterMode: ViewerMode;
  /** The deck's digital signatures; any present signature triggers the strip warning on edit. */
  signatures: SignatureSummary | undefined;
  /** Whether there are unsaved modifications. */
  isDirty: boolean;
  /** Editor history instance (used for markDirty on settings changes). */
  history: EditorHistoryResult;
  /**
   * Typeface names the loaded deck embeds (`p:embeddedFontLst`). Decides
   * whether the "Embed fonts" toggle can do anything, and which position it
   * starts in.
   */
  embeddedFontFamilies?: readonly string[];
}
/**
 * Output shape of the {@link useViewerDialogs} hook.
 *
 * Provides boolean state + setters for every dialog/modal, plus handler
 * callbacks for master view navigation, guide creation, custom show management,
 * slide-show settings, password, and accessibility.
 */
interface ViewerDialogsResult {
  /** Whether the Insert SmartArt dialog is visible. */
  isSmartArtDialogOpen: boolean;
  setIsSmartArtDialogOpen: React.Dispatch<React.SetStateAction<boolean>>;
  /** Whether the Insert Chart dialog is visible. */
  isChartDialogOpen: boolean;
  setIsChartDialogOpen: React.Dispatch<React.SetStateAction<boolean>>;
  /** Whether the equation (MathML/OMML) editor dialog is visible. */
  isEquationDialogOpen: boolean;
  setIsEquationDialogOpen: React.Dispatch<React.SetStateAction<boolean>>;
  /** Whether the hyperlink editor dialog is visible. */
  isHyperlinkDialogOpen: boolean;
  setIsHyperlinkDialogOpen: React.Dispatch<React.SetStateAction<boolean>>;
  /** Whether the set/remove password dialog is visible. */
  isPasswordDialogOpen: boolean;
  setIsPasswordDialogOpen: React.Dispatch<React.SetStateAction<boolean>>;
  /** Whether the document properties dialog is visible. */
  isDocPropsDialogOpen: boolean;
  setIsDocPropsDialogOpen: React.Dispatch<React.SetStateAction<boolean>>;
  /** Whether the font embedding panel is visible. */
  isFontEmbeddingOpen: boolean;
  setIsFontEmbeddingOpen: React.Dispatch<React.SetStateAction<boolean>>;
  /** Whether the digital signatures detail dialog is visible. */
  isDigitalSigDialogOpen: boolean;
  setIsDigitalSigDialogOpen: React.Dispatch<React.SetStateAction<boolean>>;
  /** Whether the "signatures will be stripped" warning dialog is visible. */
  isSignatureStrippedDialogOpen: boolean;
  setIsSignatureStrippedDialogOpen: React.Dispatch<React.SetStateAction<boolean>>;
  /** Whether the "Set Up Slide Show" configuration dialog is visible. */
  isSetUpSlideShowOpen: boolean;
  setIsSetUpSlideShowOpen: React.Dispatch<React.SetStateAction<boolean>>;
  isCustomShowsOpen: boolean;
  setIsCustomShowsOpen: React.Dispatch<React.SetStateAction<boolean>>;
  /** Whether the broadcast (share screen) dialog is visible. */
  isBroadcastDialogOpen: boolean;
  setIsBroadcastDialogOpen: React.Dispatch<React.SetStateAction<boolean>>;
  /** Whether the presentation is currently password-protected. */
  isPasswordProtected: boolean;
  /** The active password, or null when the presentation is not protected. */
  presentationPassword: string | null;
  /** OMML data for the equation currently being edited, or null. */
  editingEquationOmml: Record<string, unknown> | null;
  setEditingEquationOmml: React.Dispatch<React.SetStateAction<Record<string, unknown> | null>>;
  /**
   * Whether the saved file will carry the deck's embedded fonts. Read by
   * `useSerialize` via `embeddedFontSaveOptions`; false strips
   * `p:embeddedFontLst` and the `.fntdata` parts.
   */
  embedFontsEnabled: boolean;
  setEmbedFontsEnabled: React.Dispatch<React.SetStateAction<boolean>>;
  /** Whether the toggle can do anything on this deck, and why not when it cannot. */
  fontEmbedding: FontEmbeddingDescriptor;
  /** True when the container is narrower than 768px (triggers compact layout). */
  isNarrowViewport: boolean;
  /** Switches the viewer to master view mode, preserving the previous mode for restoration. */
  handleEnterMasterView: () => void;
  /** Exits master view and restores the previous mode. */
  handleCloseMasterView: () => void;
  /**
   * Selects a slide master by index and clears layout/element selection.
   * @param index - Zero-based index into the `slideMasters` array.
   */
  handleSelectMaster: (index: number) => void;
  /**
   * Selects a specific layout within a master.
   * @param masterIndex - Zero-based master index.
   * @param layoutIndex - Zero-based layout index within that master.
   */
  handleSelectLayout: (masterIndex: number, layoutIndex: number) => void;
  /**
   * Adds a horizontal or vertical guide at the canvas center.
   * @param axis - "h" for horizontal, "v" for vertical.
   */
  handleAddGuide: (axis: 'h' | 'v') => void;
  /** Creates a new empty custom show and makes it active. */
  handleCommitCustomShows: (shows: Array<{
    id: string;
    name: string;
    slideRIds: string[];
  }>, clearedSlides: PptxSlide[] | undefined) => void;
  handleCreateCustomShow: () => void;
  /** Prompts to rename the currently active custom show. */
  handleRenameActiveCustomShow: () => void;
  /** Deletes the currently active custom show. */
  handleDeleteActiveCustomShow: () => void;
  /** Adds or removes the current slide from the active custom show. */
  handleToggleCurrentSlideInActiveShow: () => void;
  /** Whether the current slide is included in the active custom show. */
  isCurrentSlideInActiveShow: boolean;
  /**
   * Persists updated presentation properties (loop, range, show type, etc.).
   * @param props - The new presentation properties to save.
   */
  handleSaveSlideShowSettings: (props: PptxPresentationProperties) => void;
  /** Toggles the subtitle overlay during presentation mode. */
  handleToggleSubtitles: () => void;
  /**
   * Sets a password on the presentation.
   * @param password - The password string to apply.
   */
  handleSetPassword: (password: string) => void;
  /** Removes password protection from the presentation. */
  handleRemovePassword: () => void;
  /** Runs an accessibility check across all slides and opens the results panel. */
  handleRunAccessibilityCheck: () => void;
}
declare function useViewerDialogs(input: UseViewerDialogsInput): ViewerDialogsResult;
interface CropSessionState {
  /** The open crop session, or null outside crop mode. */
  cropSession: CropSession | null;
  /** Mirror of `cropSession`, readable synchronously by the history gate. */
  cropSessionRef: React.MutableRefObject<CropSession | null>;
  /** Open or close the session; keeps the ref and the state in step. */
  setCropSession: (session: CropSession | null) => void;
}
/**
 * Viewer state for the two outline-authoring modes: Edit Points on one shape,
 * and the armed Freeform: Shape / Curve drawing tool. At most one is active;
 * arming a tool ends Edit Points and starting Edit Points disarms the tool.
 */
interface EditPointsModeState {
  /** The shape in Edit Points mode, or null. */
  editPointsElementId: string | null;
  setEditPointsElementId: (id: string | null) => void;
  /** The armed click-to-place drawing tool, or null. */
  activeFreeformTool: FreeformToolKind | null;
  setActiveFreeformTool: (tool: FreeformToolKind | null) => void;
}
interface SlideChangeSelection {
  /** The slide the last {@link showSlideSelection} selected on, until the next slide change. */
  slideSelectionRef: MutableRefObject<number | null>;
  /** Go to `slideIndex` and select `elementId` there (nothing, for null), across the slide change. */
  showSlideSelection: (slideIndex: number, elementId: string | null) => void;
}
/**
 * Input parameters for the {@link useViewerCoreState} hook.
 *
 * @property content - Raw binary content of the PPTX file to load. `null`/`undefined` when no file is loaded yet.
 * @property canEdit - Whether the viewer allows editing operations (false for read-only mode).
 */
interface UseViewerCoreStateInput {
  content: ArrayBuffer | Uint8Array | null | undefined;
  canEdit: boolean;
}
/**
 * The full output shape of {@link useViewerCoreState}.
 *
 * This interface exposes every ref, state value, setter, and derived field
 * that comprises the core viewer state. It is merged with {@link ViewerUIState}
 * inside {@link useViewerState} to produce the unified {@link ViewerState}.
 */
interface ViewerCoreState extends InlineEditingState, EditPointsModeState, SlideChangeSelection {
  /** Ref to the outermost container `<div>` wrapping the viewer. */
  containerRef: React$1.RefObject<HTMLDivElement | null>;
  /** Hidden `<input type="file">` used to trigger image file selection. */
  imageInputRef: React$1.RefObject<HTMLInputElement | null>;
  /** Hidden `<input type="file">` used to trigger audio/video file selection. */
  mediaInputRef: React$1.RefObject<HTMLInputElement | null>;
  /** Mutable ref mirroring `activeSlideIndex` for use in event handlers that must not re-subscribe on index change. */
  activeSlideIndexRef: React$1.MutableRefObject<number>;
  /** The autosave engine, which receives in-progress inline text (set by useAutosave). */
  autosaveDraftSinkRef: React$1.MutableRefObject<InlineTextDraftSink | null>;
  /** Tracks the in-progress drag operation (move) for element(s). */
  dragStateRef: React$1.MutableRefObject<DragState | null>;
  /** Tracks the in-progress resize operation for an element. */
  resizeStateRef: React$1.MutableRefObject<ResizeState | null>;
  /** Tracks the in-progress shape adjustment handle drag. */
  shapeAdjustmentDragStateRef: React$1.MutableRefObject<ShapeAdjustmentDragState | null>;
  /** Tracks the in-progress marquee (lasso) selection rectangle. */
  marqueeStateRef: React$1.MutableRefObject<MarqueeSelectionState | null>;
  /** Whether the user is currently performing a freeform drawing stroke. */
  isDrawingRef: React$1.MutableRefObject<boolean>;
  /**
   * Set right after a drag/resize/adjustment gesture that actually moved the
   * element commits, and consumed by the next element click.
   *
   * A gesture that repositions an already-selected element (e.g. dragging its
   * body, or pulling an SE resize handle that visually tracks the pointer 1:1)
   * ends with the pointer back over the same DOM node it went down on, so the
   * browser still fires a native `click` there after `pointerup`. Without this
   * guard that click satisfies the "clicked an already-selected element again"
   * rule and silently opens the inline text editor, whose very next blur
   * rebuilds `textSegments` from plain text (dropping OOXML round-trip-only
   * fields like `endParaRunProperties`) and pushes a spurious extra undo step
   * that made a single Ctrl+Z look like it did nothing.
   */
  justInteractedRef: React$1.MutableRefObject<boolean>;
  /**
   * The canvas's move/resize gesture controller, set by `usePointerHandlers`
   * and started by the press handlers (see canvas-gestures.ts).
   */
  gestureControllerRef: React$1.MutableRefObject<CanvasGestures | null>;
  /**
   * Interim ("live preview") Y.Doc write channel. Drag/resize and inline
   * typing publish through it so remote peers see the gesture before it
   * commits to `slides`; dormant until collaboration attaches a doc.
   */
  livePatcher: CollaborationLivePatcher;
  /** Current viewer mode (edit, view, present, master, etc.). */
  mode: ViewerMode;
  setMode: React$1.Dispatch<React$1.SetStateAction<ViewerMode>>;
  /** Whether the presentation content is currently being loaded/parsed. */
  loading: boolean;
  setLoading: React$1.Dispatch<React$1.SetStateAction<boolean>>;
  /** Webfont download progress while a load waits for its fonts (after a short delay), else `null`. */
  fontProgress: DeckWebfontProgress | null;
  setFontProgress: React$1.Dispatch<React$1.SetStateAction<DeckWebfontProgress | null>>;
  /** Non-null when an error occurred during loading or processing. */
  error: string | null;
  setError: React$1.Dispatch<React$1.SetStateAction<string | null>>;
  /** The ordered array of all slides in the presentation. */
  slides: PptxSlide[];
  setSlides: React$1.Dispatch<React$1.SetStateAction<PptxSlide[]>>;
  /** Latest logical deck, including edits queued before an explicit batch. */
  slidesRef: React$1.MutableRefObject<PptxSlide[]>;
  /** Layout/master placeholder elements keyed by slide id, used for template rendering. */
  templateElementsBySlideId: Record<string, PptxElement[]>;
  setTemplateElementsBySlideId: React$1.Dispatch<React$1.SetStateAction<Record<string, PptxElement[]>>>;
  /** Width and height of the slide canvas in CSS pixels. */
  canvasSize: CanvasSize;
  setCanvasSize: React$1.Dispatch<React$1.SetStateAction<CanvasSize>>;
  /**
   * `p:sldSz` in EMU, seeded from the loaded deck and updated by Design >
   * Slide Size. It is what a save persists: the pixel `canvasSize` above
   * cannot round-trip a preset (Ledger's 12179300 EMU is 1278.5px, and the
   * integer pixel it rounds to costs the deck its `ppSlideSizeLedgerPaper`
   * identity). `undefined` until a deck loads or the user picks a preset.
   */
  slideSizeEmu: SlideSizeEmu | undefined;
  setSlideSizeEmu: React$1.Dispatch<React$1.SetStateAction<SlideSizeEmu | undefined>>;
  /** Zero-based index of the currently active (visible) slide. */
  activeSlideIndex: number;
  setActiveSlideIndex: React$1.Dispatch<React$1.SetStateAction<number>>;
  /** ID of the single primarily-selected element (null when nothing is selected). */
  selectedElementId: string | null;
  setSelectedElementId: React$1.Dispatch<React$1.SetStateAction<string | null>>;
  /** IDs for multi-selection (non-empty when multiple elements are selected). */
  selectedElementIds: string[];
  setSelectedElementIds: React$1.Dispatch<React$1.SetStateAction<string[]>>;
  /** Whether unsaved changes exist in the presentation. */
  isDirty: boolean;
  setIsDirty: React$1.Dispatch<React$1.SetStateAction<boolean>>;
  /** Whether the user is editing template/layout elements rather than slide elements. */
  editTemplateMode: boolean;
  setEditTemplateMode: React$1.Dispatch<React$1.SetStateAction<boolean>>;
  /** The shape type to use when the user draws the next new shape. */
  newShapeType: SupportedShapeType;
  setNewShapeType: React$1.Dispatch<React$1.SetStateAction<SupportedShapeType>>;
  /** In-memory clipboard payload for internal copy/paste of elements. */
  clipboardPayload: ElementClipboardPayload | null;
  setClipboardPayload: React$1.Dispatch<React$1.SetStateAction<ElementClipboardPayload | null>>;
  /** Monotonically-increasing nonce bumped after each pointer commit to trigger re-renders. */
  pointerCommitNonce: number;
  setPointerCommitNonce: React$1.Dispatch<React$1.SetStateAction<number>>;
  /** Header/footer configuration for the presentation. */
  headerFooter: PptxHeaderFooter;
  setHeaderFooter: React$1.Dispatch<React$1.SetStateAction<PptxHeaderFooter>>;
  firstSlideNumber: number | undefined;
  setFirstSlideNumber: React$1.Dispatch<React$1.SetStateAction<number | undefined>>;
  /** Available slide layout options (path + display name). */
  layoutOptions: Array<{
    path: string;
    name: string;
  }>;
  setLayoutOptions: React$1.Dispatch<React$1.SetStateAction<Array<{
    path: string;
    name: string;
  }>>>;
  /** All slide masters parsed from the presentation. */
  slideMasters: PptxSlideMaster[];
  setSlideMasters: React$1.Dispatch<React$1.SetStateAction<PptxSlideMaster[]>>;
  /** Modern (`p188:person`) comment authors, for the `@`-mention typeahead. */
  modernCommentAuthors: PptxModernCommentAuthor[];
  setModernCommentAuthors: React$1.Dispatch<React$1.SetStateAction<PptxModernCommentAuthor[]>>;
  /** The deck's "Recent Colors" row (`p:clrMru`), most-recent-first. */
  recentColors: string[];
  setRecentColors: React$1.Dispatch<React$1.SetStateAction<string[]>>;
  /** The currently active theme applied to the presentation. */
  theme: PptxTheme | undefined;
  /**
   * The real slides and template elements while a Design gallery hover preview shows over them.
   * Save, autosave and recovery snapshots serialize these, never the previewed look.
   */
  deckStyleHeldRef: React$1.MutableRefObject<{
    slides: PptxSlide[];
    templateElementsBySlideId: Record<string, PptxElement[]>;
  } | undefined>;
  setTheme: React$1.Dispatch<React$1.SetStateAction<PptxTheme | undefined>>;
  /** Parsed table style definitions from `ppt/tableStyles.xml`. */
  tableStyleMap: ParsedTableStyleMap | undefined;
  setTableStyleMap: React$1.Dispatch<React$1.SetStateAction<ParsedTableStyleMap | undefined>>;
  /** `ppt/tableStyles.xml`'s `<a:tblStyleLst @def>` default style GUID. */
  tableStylesDefaultId: string | undefined;
  setTableStylesDefaultId: React$1.Dispatch<React$1.SetStateAction<string | undefined>>;
  /**
   * Style GUIDs deleted from `tableStyleMap` via the table style editor,
   * pending removal from `ppt/tableStyles.xml` on the next save. See
   * `tableStyleSaveOptions` / `applyTableStyleDelete` in `pptx-viewer-shared`.
   */
  tableStylesToDelete: string[];
  setTableStylesToDelete: React$1.Dispatch<React$1.SetStateAction<string[]>>;
  /** Available theme presets the user can switch between. */
  themeOptions: PptxThemeOption[];
  setThemeOptions: React$1.Dispatch<React$1.SetStateAction<PptxThemeOption[]>>;
  /** Custom slide shows defined in the presentation. */
  customShows: PptxCustomShow[];
  setCustomShows: React$1.Dispatch<React$1.SetStateAction<PptxCustomShow[]>>;
  /** ID of the currently active custom show, or null for normal show. */
  activeCustomShowId: string | null;
  setActiveCustomShowId: React$1.Dispatch<React$1.SetStateAction<string | null>>;
  /** Slide sections for organizational grouping. */
  sections: PptxSection[];
  setSections: React$1.Dispatch<React$1.SetStateAction<PptxSection[]>>;
  /** Presentation-level properties (loop, show type, subtitles, etc.). */
  presentationProperties: PptxPresentationProperties;
  setPresentationProperties: React$1.Dispatch<React$1.SetStateAction<PptxPresentationProperties>>;
  /**
   * View properties parsed from `ppt/viewProps.xml` (`p:viewPr`): grid
   * spacing, snap/guide toggles, last view, splitter state, etc. This is the
   * ONLY correct source for `gridSpacing` -- `p:gridSpacing` lives under
   * `p:viewPr`, never under `p:presentationPr`.
   */
  viewProperties: PptxViewProperties | undefined;
  setViewProperties: React$1.Dispatch<React$1.SetStateAction<PptxViewProperties | undefined>>;
  /** Notes master slide definition (background, elements, styles). */
  notesMaster: PptxNotesMaster | undefined;
  setNotesMaster: React$1.Dispatch<React$1.SetStateAction<PptxNotesMaster | undefined>>;
  /** Handout master definition for print handout layouts. */
  handoutMaster: PptxHandoutMaster | undefined;
  setHandoutMaster: React$1.Dispatch<React$1.SetStateAction<PptxHandoutMaster | undefined>>;
  /** Canvas dimensions for the notes page view (may differ from slide canvas). */
  notesCanvasSize: CanvasSize | undefined;
  setNotesCanvasSize: React$1.Dispatch<React$1.SetStateAction<CanvasSize | undefined>>;
  /** User-defined custom document properties. */
  customProperties: PptxCustomProperty[];
  setCustomProperties: React$1.Dispatch<React$1.SetStateAction<PptxCustomProperty[]>>;
  /** Tag collections associated with slides or elements. */
  tagCollections: PptxTagCollection[];
  setTagCollections: React$1.Dispatch<React$1.SetStateAction<PptxTagCollection[]>>;
  /** OPC core properties (title, author, created date, etc.). */
  coreProperties: PptxCoreProperties | undefined;
  setCoreProperties: React$1.Dispatch<React$1.SetStateAction<PptxCoreProperties | undefined>>;
  /** Application-level properties (company, version, etc.). */
  appProperties: PptxAppProperties | undefined;
  setAppProperties: React$1.Dispatch<React$1.SetStateAction<PptxAppProperties | undefined>>;
  /** Fonts embedded within the PPTX file. */
  embeddedFonts: PptxEmbeddedFont[];
  setEmbeddedFonts: React$1.Dispatch<React$1.SetStateAction<PptxEmbeddedFont[]>>;
  /** Whether the loaded presentation contains VBA macros. */
  hasMacros: boolean;
  setHasMacros: React$1.Dispatch<React$1.SetStateAction<boolean>>;
  /**
   * The loaded deck's digital signatures with their verified state (`PptxData.signatures`),
   * absent when it has none. Every signature surface derives from it through
   * `signatureStatusView`, so a deck reads as signed only when its signatures verify.
   */
  signatures: SignatureSummary | undefined;
  setSignatures: React$1.Dispatch<React$1.SetStateAction<SignatureSummary | undefined>>;
  /** Zero-based index of the selected slide master in master view. */
  activeMasterIndex: number;
  setActiveMasterIndex: React$1.Dispatch<React$1.SetStateAction<number>>;
  /** Index of the selected layout within the active master, or null when viewing the master itself. */
  activeLayoutIndex: number | null;
  setActiveLayoutIndex: React$1.Dispatch<React$1.SetStateAction<number | null>>;
  /** The mode the viewer was in before entering master view (to restore on close). */
  preMasterMode: ViewerMode;
  setPreMasterMode: React$1.Dispatch<React$1.SetStateAction<ViewerMode>>;
  /** Active tab within the master view: slides (default), notes, or handout. */
  masterViewTab: MasterViewTab;
  setMasterViewTab: React$1.Dispatch<React$1.SetStateAction<MasterViewTab>>;
  /** Handout slides-per-page setting (1, 2, 3, 4, 6, or 9). */
  handoutSlidesPerPage: number;
  setHandoutSlidesPerPage: React$1.Dispatch<React$1.SetStateAction<number>>;
  /** The slide object at `activeSlideIndex`, or undefined if out of bounds. */
  activeSlide: PptxSlide | undefined;
  /** Template (layout/master placeholder) elements for the active slide. */
  templateElements: PptxElement[];
  /** Fast id-to-element lookup map covering both slide and template elements. */
  elementLookup: Map<string, PptxElement>;
  /** The single primarily-selected element, resolved from `selectedElementId`. */
  selectedElement: PptxElement | null;
  /** Union of `selectedElementIds` and `selectedElementId`: the canonical list of selected ids. */
  effectiveSelectedIds: string[];
  /** Set form of `effectiveSelectedIds` for O(1) membership checks. */
  selectedElementIdSet: Set<string>;
  /** Resolved element objects for all selected ids. */
  selectedElements: PptxElement[];
  /** The currently active master in master view. */
  activeMaster: PptxSlideMaster | undefined;
  /** The currently active layout in master view. */
  activeLayout: PptxSlideLayout | undefined;
  /** Elements for the currently active master or layout in master view. */
  masterViewElements: PptxElement[];
  /** Elements for the notes master (when notes tab is active). */
  notesMasterElements: PptxElement[];
  /** Elements for the handout master (when handout tab is active). */
  handoutMasterElements: PptxElement[];
}
/**
 * Initializes and returns the core viewer state (refs, useState values,
 * and derived element/master state).
 *
 * @param _input - Content and edit-mode flag (used by upstream wiring; the
 *   hook itself does not consume them directly; they flow through
 *   useContentLifecycle).
 * @returns A {@link ViewerCoreState} object containing every ref, state
 *   value, setter, and derived field.
 */
declare function useViewerCoreState(_input: UseViewerCoreStateInput): ViewerCoreState;
interface ViewerUIState {
  isCompactToolbarOpen: boolean;
  setIsCompactToolbarOpen: React.Dispatch<React.SetStateAction<boolean>>;
  toolbarSection: ToolbarSection;
  setToolbarSection: React.Dispatch<React.SetStateAction<ToolbarSection>>;
  isSlidesPaneOpen: boolean;
  setIsSlidesPaneOpen: React.Dispatch<React.SetStateAction<boolean>>;
  /** The phone Insert sheet (bottom bar > Insert). */
  isMobileInsertOpen: boolean;
  setIsMobileInsertOpen: React.Dispatch<React.SetStateAction<boolean>>;
  isInspectorPaneOpen: boolean;
  setIsInspectorPaneOpen: React.Dispatch<React.SetStateAction<boolean>>;
  isSlideNotesCollapsed: boolean;
  setIsSlideNotesCollapsed: React.Dispatch<React.SetStateAction<boolean>>;
  isOverflowMenuOpen: boolean;
  setIsOverflowMenuOpen: React.Dispatch<React.SetStateAction<boolean>>;
  isSidebarCollapsed: boolean;
  setIsSidebarCollapsed: React.Dispatch<React.SetStateAction<boolean>>;
  sidebarPanelMode: string;
  setSidebarPanelMode: React.Dispatch<React.SetStateAction<string>>;
  /** The Format pane's open sections and launch requests (one per viewer). */
  formatPane: FormatPaneController;
  showSlideSorter: boolean;
  setShowSlideSorter: React.Dispatch<React.SetStateAction<boolean>>;
  showReadingView: boolean;
  setShowReadingView: React.Dispatch<React.SetStateAction<boolean>>;
  /** PowerPoint's Outline view: the deck as editable indented text. */
  showOutlineView: boolean;
  setShowOutlineView: React.Dispatch<React.SetStateAction<boolean>>;
  isShortcutHelpOpen: boolean;
  setIsShortcutHelpOpen: React.Dispatch<React.SetStateAction<boolean>>;
  isAccessibilityPanelOpen: boolean;
  setIsAccessibilityPanelOpen: React.Dispatch<React.SetStateAction<boolean>>;
  accessibilityIssues: AccessibilityIssue[];
  setAccessibilityIssues: React.Dispatch<React.SetStateAction<AccessibilityIssue[]>>;
  contextMenuState: ElementContextMenuState | null;
  setContextMenuState: React.Dispatch<React.SetStateAction<ElementContextMenuState | null>>;
  /** The empty-canvas (no element hit) right-click menu; mutually exclusive with `contextMenuState`. */
  canvasContextMenuState: CanvasContextMenuState | null;
  setCanvasContextMenuState: React.Dispatch<React.SetStateAction<CanvasContextMenuState | null>>;
  tableEditorState: TableCellEditorState | null;
  setTableEditorState: React.Dispatch<React.SetStateAction<TableCellEditorState | null>>;
  spellCheckEnabled: boolean;
  setSpellCheckEnabled: React.Dispatch<React.SetStateAction<boolean>>;
  showGrid: boolean;
  setShowGrid: React.Dispatch<React.SetStateAction<boolean>>;
  showRulers: boolean;
  setShowRulers: React.Dispatch<React.SetStateAction<boolean>>;
  /** Whether the drawing guides are painted on the canvas (View ▸ Guides). */
  showGuides: boolean;
  setShowGuides: React.Dispatch<React.SetStateAction<boolean>>;
  snapToGrid: boolean;
  setSnapToGrid: React.Dispatch<React.SetStateAction<boolean>>;
  snapToShape: boolean;
  setSnapToShape: React.Dispatch<React.SetStateAction<boolean>>;
  guides: Array<{
    id: string;
    axis: 'h' | 'v';
    position: number;
  }>;
  setGuides: React.Dispatch<React.SetStateAction<Array<{
    id: string;
    axis: 'h' | 'v';
    position: number;
  }>>>;
  marqueeSelectionState: MarqueeSelectionState | null;
  setMarqueeSelectionState: React.Dispatch<React.SetStateAction<MarqueeSelectionState | null>>;
  snapLines: Array<{
    axis: string;
    position: number;
  }>;
  setSnapLines: React.Dispatch<React.SetStateAction<Array<{
    axis: string;
    position: number;
  }>>>;
  mediaDataUrls: Map<string, string>;
  setMediaDataUrls: React.Dispatch<React.SetStateAction<Map<string, string>>>;
  activeTool: DrawingTool;
  setActiveTool: React.Dispatch<React.SetStateAction<DrawingTool>>;
  drawingColor: string;
  setDrawingColor: React.Dispatch<React.SetStateAction<string>>;
  drawingWidth: number;
  setDrawingWidth: React.Dispatch<React.SetStateAction<number>>;
  isThemeEditorOpen: boolean;
  setIsThemeEditorOpen: React.Dispatch<React.SetStateAction<boolean>>;
  isThemeGalleryOpen: boolean;
  setIsThemeGalleryOpen: React.Dispatch<React.SetStateAction<boolean>>;
  formatPainterActive: boolean;
  setFormatPainterActive: React.Dispatch<React.SetStateAction<boolean>>;
  isSelectionPaneOpen: boolean;
  setIsSelectionPaneOpen: React.Dispatch<React.SetStateAction<boolean>>;
  eyedropperActive: boolean;
  setEyedropperActive: React.Dispatch<React.SetStateAction<boolean>>;
}
declare function useViewerUIState(inspectorInitiallyOpen?: boolean): ViewerUIState;
/**
 * Input parameters for the {@link useViewerState} hook.
 *
 * @property content - Raw PPTX binary data, or null/undefined when no file is loaded.
 * @property canEdit - Whether the viewer should enable editing capabilities.
 */
interface UseViewerStateInput {
  content: ArrayBuffer | Uint8Array | null | undefined;
  canEdit: boolean;
  inspectorInitiallyOpen?: boolean | undefined;
}
/**
 * The unified viewer state: intersection of core state (slides, elements,
 * refs, presentation metadata) and UI state (panel toggles, tools, grid/snap).
 */
type ViewerState = ViewerCoreState & ViewerUIState & CropSessionState;
/**
 * Composes core and UI state into a single unified state object.
 *
 * This hook is the entry point consumed by the main PowerPointViewer component.
 * It merges the results of two sub-hooks into one spread so downstream hooks
 * can accept a single `ViewerState` parameter.
 *
 * @param input - The binary content and edit-mode flag.
 * @returns The merged {@link ViewerState} containing every ref, state value, and setter.
 */
declare function useViewerState(input: UseViewerStateInput): ViewerState;
interface UseEditorOperationsInput {
  state: ViewerState;
  history: EditorHistoryResult;
  zoom: {
    editorScale: number;
    canvasStageRef: React$1.RefObject<HTMLDivElement | null>;
  };
  mode: ViewerMode;
  canEdit: boolean;
  slides: PptxSlide[];
  activeSlide: PptxSlide | undefined;
  activeSlideIndex: number;
  selectedElement: PptxElement | null;
  selectedElementId: string | null;
  selectedElementIds: string[];
  canvasSize: CanvasSize;
  dialogs: ViewerDialogsResult;
  presentation: UsePresentationModeResult;
  /** Display name for comment authoring. */
  userName?: string;
  /** Ref to the loaded PPTX handler; populated by the content-lifecycle hook. */
  handlerRef?: React$1.RefObject<PptxHandler | null> | React$1.MutableRefObject<PptxHandler | null>;
  /** AutoCorrect transform applied to committed inline text edits. */
  transformCommittedText?: (text: string, previous?: string) => string;
  /** Host keyboard customisation, forwarded to the Find shortcut. */
  keyboard?: ResolvedKeyboardCustomization;
  /** Host `listConversionScope`: bare-caret Bullets / Numbering reach; forwarded to the text ops. */
  listConversionScope?: ListConversionScope;
}
interface EditorOperationsResult {
  ops: ElementOperations;
  sectionOps: SectionOperations;
  findReplace: ReturnType<typeof useFindReplace>;
  comments: ReturnType<typeof useComments>;
  canvasHandlers: CanvasInteractionHandlers;
  insertHandlers: InsertElementHandlers;
  manipulation: ElementManipulationHandlers;
  /** Paste Special (Ctrl+Alt+V) dialog + the post-paste Paste Options toolbar. */
  pasteSpecial: UsePasteSpecialResult;
  slideOps: SlideManagementHandlers;
  tableOps: TableOperationHandlers;
  /**
   * Ctrl/Cmd+Shift+C: copy the selected element's format, the same capture
   * the format-painter ribbon toggle triggers, without requiring a
   * follow-up click to apply it.
   */
  copyFormatFromSelection: () => void;
  /**
   * Ctrl/Cmd+Shift+V: apply whatever format `copyFormatFromSelection` (or the
   * ribbon's format painter) captured onto every given element id, then
   * clear the copied format the same way the click-to-apply path does.
   */
  pasteFormatToSelection: (targetIds: string[]) => void;
}
declare function useEditorOperations(input: UseEditorOperationsInput): EditorOperationsResult;
type CanvasImagePasteHandlers = Pick<EditorImagePasteOptions, 'getTarget' | 'insertElement' | 'insertTextBox'> & {
  /** Rich text paste into the inline text editor (shared `attachInlineRichPaste`). */
  richText?: InlineRichPasteOptions;
};
/**
 * Table band / header / emphasis styling for the React table renderer.
 *
 * The resolution itself (`ppt/tableStyles.xml` lookup, whole-table and banded
 * fills, header / total / first / last emphasis, `a:fontRef@idx` font resolution,
 * gradient and pattern fills) lives in `pptx-viewer-shared`, so every binding
 * paints a table the same way. This module is the React adapter: it narrows the
 * element, maps the theme onto the shared context, and hands back a
 * `CSSProperties` object.
 *
 * @module viewer/utils/table-band-style
 */
/** Context for resolving table style colours from the theme. */
interface TableStyleContext {
  tableStyleMap?: ParsedTableStyleMap;
  theme?: PptxTheme;
}
type ElementRenderErrorHandler = ElementRenderErrorHandler$1;
/** Wiring for Edit Points and the Freeform: Shape / Curve tools. */
interface OutlineAuthoringProps {
  /** The shape in Edit Points mode, or null. */
  editPointsElementId: string | null;
  /** Edit Points menu commands the host hid. */
  hiddenEditPointsCommands?: ReadonlySet<EditPointsCommandId>;
  /** Apply one Edit Points edit (one undo step). */
  onCommitEditPoints: (elementId: string, patch: EditPointsElementPatch) => void;
  onExitEditPoints: () => void;
  /** The armed drawing tool, or null. */
  freeformTool: FreeformToolKind | null;
  /** Insert a drawn freeform (the tool then disarms). */
  onFreeformCommit: (element: ShapePptxElement) => void;
  onFreeformCancel: () => void;
}
interface ZoomViewport {
  canvasViewportRef: React$1.RefObject<HTMLDivElement | null>;
  /** Optional mount notification for hook-owned fit and wheel listeners. */
  setCanvasViewportNode?: React$1.RefCallback<HTMLDivElement>;
  editWrapperRef: React$1.RefObject<HTMLDivElement | null>;
  canvasStageRef: React$1.RefObject<HTMLDivElement | null>;
  editorScale: number;
}
interface SlideCanvasProps {
  /** Reports an element omitted after a React render/lifecycle error; defaults to console.error. */
  onElementRenderError?: ElementRenderErrorHandler;
  /**
   * Draw the deck's linked web content: `externalContent.allowed` from the building blocks.
   * Unset keeps the surrounding viewer's choice, and withholds it outside a viewer.
   */
  linkedContent?: boolean;
  /** The viewer-owned live channel; absent for static/custom non-collaborative canvases. */
  livePatcher?: CollaborationLivePatcher;
  registerInlineEditReader?: (elementId: string, read: () => InlineListReadResult) => () => void;
  /** Native image paste commands supplied by the stock or headless editor. */
  imagePaste?: CanvasImagePasteHandlers;
  activeSlide: PptxSlide | undefined;
  templateElements: PptxElement[];
  canvasSize: CanvasSize;
  zoom: ZoomViewport;
  mode: ViewerMode;
  canEdit: boolean;
  editTemplateMode: boolean;
  selectedElementIdSet: Set<string>;
  selectedElement: PptxElement | null;
  inlineEditingElementId: string | null;
  inlineEditingText: string;
  spellCheckEnabled: boolean;
  mediaDataUrls: Map<string, string>;
  tableEditorState: TableCellEditorState | null;
  marqueeSelectionState: MarqueeSelectionState | null;
  snapLines: Array<{
    axis: string;
    position: number;
  }>;
  showGrid: boolean;
  /** Grid spacing in CSS px (derived from PPTX gridSpacing EMUs). */
  gridSpacingPx?: number;
  showRulers: boolean;
  /** Unit system for rulers (default: inches). */
  rulerUnit?: RulerUnit;
  guides: Array<{
    id: string;
    axis: 'h' | 'v';
    position: number;
  }>;
  presentationElementStates?: Map<string, ElementAnimationState>;
  presentationKeyframesCss?: string;
  onClick: (elementId: string, e: React$1.MouseEvent) => void;
  onDoubleClick: (elementId: string, e: React$1.MouseEvent) => void;
  onMouseDown: (elementId: string, e: React$1.MouseEvent) => void;
  onContextMenu: (elementId: string, e: React$1.MouseEvent) => void;
  /** Called when the user presses mouse down on empty canvas space. */
  onCanvasMouseDown?: (e: React$1.MouseEvent) => void;
  /** Right-click on empty canvas (no element hit); opens the canvas context menu. */
  onCanvasContextMenu?: (e: React$1.MouseEvent) => void;
  onResizePointerDown: (elementId: string, e: React$1.MouseEvent, handle: string) => void;
  onAdjustmentPointerDown: (elementId: string, e: React$1.MouseEvent, descriptor: ShapeAdjustmentHandleDescriptor) => void;
  /** Commit a new rotation (degrees) when the on-canvas rotate handle is dragged. */
  onRotate?: (elementId: string, rotationDeg: number) => void;
  onInlineEditChange: (text: string, snapshot?: InlineTextEditSnapshot) => void;
  onInlineEditCommit: () => void;
  onInlineEditCancel: () => void;
  onTableCellSelect: (cell: Omit<TableCellEditorState, 'elementId'> | null, elementId: string) => void;
  /** Called when an edited table cell should be committed. */
  onCommitCellEdit?: (elementId: string, rowIndex: number, colIndex: number, text: string, end?: ooxml_ui_pptx.TableCellEditEnd) => void;
  /**
   * Commit a partial update to a SmartArt element from inline (on-canvas) node
   * editing. Routed to the same element-update path the inspector uses (undo/redo
   * + dirty marking). When absent, inline SmartArt editing is disabled.
   */
  onUpdateSmartArtElement?: (elementId: string, updates: Partial<PptxElement>) => void;
  /**
   * Apply a text-style toggle (Ctrl/Cmd+B/I/U) to the element being
   * inline-edited. Routed to the same updateSelectedTextStyle path as the
   * toolbar. When absent, the inline formatting shortcuts are inert.
   */
  onFormatText?: (updates: Partial<TextStyle>) => void;
  /** Called when table column widths are resized. */
  onResizeTableColumns?: (elementId: string, newWidths: number[]) => void;
  /** Called when a table row is resized. */
  onResizeTableRow?: (elementId: string, rowIndex: number, newHeight: number) => void;
  /** Find & Replace results (all matches across all slides). */
  findResults?: ReadonlyArray<{
    slideIndex: number;
    elementId: string;
    segmentIndex: number;
    startOffset: number;
    length: number;
  }>;
  /** Index of the currently focused find result (-1 for none). */
  findResultIndex?: number;
  /** Index of the currently visible slide (needed to filter find results). */
  activeSlideIndex?: number;
  /** Currently active drawing tool ("select" means no drawing overlay). */
  activeTool?: DrawingTool;
  /** Stroke colour for pen / highlighter. */
  drawingColor?: string;
  /** Stroke width for pen / highlighter. */
  drawingWidth?: number;
  /** Ref that is true while a pointer stroke is in progress. */
  isDrawingRef?: React$1.RefObject<boolean>;
  /** Called when a completed ink stroke should be added to the slide. */
  onAddInkElement?: (ink: InkPptxElement) => void;
  /** Called when a freeform drawing stroke should be added as a shape element. */
  onAddFreeformShape?: (shape: ShapePptxElement) => void;
  /** Called when the eraser tool removes an ink element. */
  onEraseInkElement?: (elementId: string) => void;
  /** Called when a shape-level action is clicked (e.g. slide jump, URL). */
  onActionClick?: (elementId: string, action: PptxAction) => void;
  /** Called when a text-level hyperlink is clicked. */
  onHyperlinkClick?: (url: string) => void;
  /** Comments for the current slide (used for on-canvas markers). */
  comments?: PptxComment[];
  /** Whether to show comment markers on the slide canvas. */
  showCommentMarkers?: boolean;
  /** Called when a comment marker is clicked. */
  onCommentMarkerClick?: (commentId: string) => void;
  onMoveGuide?: (guideId: string, position: number) => void;
  onDeleteGuide?: (guideId: string) => void;
  onCreateGuideFromRuler?: (axis: 'h' | 'v', positionPx: number) => void;
  /**
   * Commits the slide's animation list after an on-canvas motion-path edit
   * (dragging the path's end handle). Absent means the path is drawn but
   * read-only.
   */
  onUpdateSlideAnimations?: (animations: PptxElementAnimation[]) => void;
  /** When true, shows connection sites on shapes and enables connector drawing. */
  connectorCreationMode?: boolean;
  /** Called when a new connector is created between two shapes. */
  onCreateConnector?: (connector: ConnectorPptxElement) => void;
  /** All slides in the presentation (for zoom element thumbnails). */
  allSlides?: readonly PptxSlide[];
  /** Callback fired when a zoom element is clicked in presentation mode. */
  onZoomClick?: (target: ZoomNavigationTarget, returnSlideIndex: number) => void;
  /** Index of the current slide (for zoom return navigation). */
  sourceSlideIndex?: number;
  /** Context for text field placeholder substitution (slide number, header/footer, etc.). */
  fieldContext?: FieldSubstitutionContext;
  /** Theme + table style map for resolving table band/header colours. */
  tableStyleContext?: TableStyleContext;
  /** Optional collaboration cursor overlay rendered on top of the canvas. */
  collaborationOverlay?: React$1.ReactNode;
  /**
   * When true, the stage marks itself `data-pptx-ai-active` so element colour
   * changes tween while the AI assistant is working (see AiFocusHighlightOverlay).
   */
  aiActive?: boolean;
  outlineAuthoring?: OutlineAuthoringProps;
}
interface SlidesPaneSidebarProps {
  /** Reports an element omitted from a thumbnail; defaults to console.error. */
  onElementRenderError?: ElementRenderErrorHandler;
  /**
   * Draw the deck's linked web content: `externalContent.allowed` from the building blocks.
   * Unset keeps the surrounding viewer's choice, and withholds it outside a viewer.
   */
  linkedContent?: boolean;
  slides: PptxSlide[];
  templateElementsBySlideId: Record<string, PptxElement[]>;
  activeSlideIndex: number;
  canvasSize: CanvasSize;
  sectionGroups: SlideSectionGroup[];
  isOpen: boolean;
  canEdit: boolean;
  onSelectSlide: (index: number) => void;
  onSlideContextMenu: (e: React$1.MouseEvent, index: number) => void;
  onMoveSlide: (fromIndex: number, toIndex: number) => void;
  onAddSlide: () => void;
  onAddSlideAfter: (index: number) => void;
  onDuplicateSlides: (indexes: number[]) => void;
  onDeleteSlides: (indexes: number[]) => void;
  onHideSlides: (indexes: number[]) => void;
  /** Makes `index` active, then opens the Layout gallery anchored at (x, y). */
  onOpenLayoutForSlide: (index: number, x: number, y: number) => void;
  onCollapse: () => void;
  onAddSection?: (name: string, afterSlideIndex: number) => void;
  onRenameSection?: (sectionId: string, newName: string) => void;
  onDeleteSection?: (sectionId: string) => void;
  onMoveSectionUp?: (sectionId: string) => void;
  onMoveSectionDown?: (sectionId: string) => void;
  /**
   * Persist the collapse flag onto the section model, so it round-trips
   * through save exactly as it does in the other four bindings.
   */
  onToggleSectionCollapse?: (sectionId: string) => void;
  /** Recorded rehearsal timings in ms, keyed by slide index. */
  rehearsalTimings?: Record<number, number>;
  /** Width of the panel in pixels (for resizable panels). */
  panelWidth?: number;
  /**
   * Presentation-wide field context (date/header/footer/custom props) so
   * thumbnails substitute the same field placeholders as the canvas.
   */
  fieldContext?: FieldSubstitutionContext;
  /** Theme + table style map so thumbnails resolve table band/header colours. */
  tableStyleContext?: TableStyleContext;
}
/** The one autosave status every binding renders (`PptxAutosaveStatus` in `ooxml-ui/pptx`). */
type AutosaveStatus = PptxAutosaveStatus;
interface UseAutosaveInput {
  /** Whether the document has unsaved changes. */
  isDirty: boolean;
  /** File path or name of the currently-open PPTX. Required for autosave to work. */
  filePath: string | undefined;
  /** Serialise current editor state to a Uint8Array. */
  serializeSlides: () => Promise<Uint8Array | null>;
  /**
   * Autosave interval in seconds.
   *
   * @deprecated Pass {@link intervalMs} instead. Seconds cannot express the
   * short cadence a host may legitimately ask for. Ignored when `intervalMs`
   * is given.
   */
  intervalSeconds?: number;
  /**
   * Autosave interval in milliseconds, already resolved by the shared
   * `resolveAutosaveIntervalMs` (host prop > File > Options > Save AutoRecover
   * cadence > 120s default). Wins over {@link intervalSeconds}.
   */
  intervalMs?: number;
  /**
   * Whether autosave is enabled: the resolved `active` from the shared
   * `resolveAutosaveActivation`, NOT the raw title-bar toggle.
   */
  enabled?: boolean;
  /** Host storage; its recovery methods replace IndexedDB when it has them. */
  storage?: DocumentStorage;
  /**
   * The values a snapshot is built from (reassigned, never mutated), read on
   * every render. While `isDirty`, a change in any of them is an edit that
   * starts the AutoRecover interval; unchanged values never cause a rewrite.
   * Omit it and only the clean-to-dirty transition counts as an edit.
   */
  getChangeSources?: () => readonly unknown[];
  /** Called with the serialised deck after each snapshot is written (the host's `onAutosave`). */
  onSaved?: ((data: Uint8Array) => void) | undefined;
  /** Receives the engine so in-progress inline text counts as an edit (`reportInlineTextDraft`). */
  inlineDraftSinkRef?: MutableRefObject<InlineTextDraftSink | null>;
  /** The element whose inline editor is open; a closed editor's draft is dropped. */
  getInlineEditingId?: () => string | null;
}
interface UseAutosaveResult {
  /** Current autosave status for display in the StatusBar. */
  autosaveStatus: AutosaveStatus;
  /** Manually trigger an autosave right now. */
  triggerAutosave: () => Promise<void>;
}
declare function useAutosave(input: UseAutosaveInput): UseAutosaveResult;
interface UseViewerBuildingBlocksInput extends ViewportFitOptions, UseViewerBuildingBlocksActionsOptions {
  /** Reports an element omitted after a React render/lifecycle error; defaults to console.error. */
  onElementRenderError?: ElementRenderErrorHandler;
  /** Optional collaboration, including a host-owned document and presence session. */
  collaboration?: CollaborationInput;
  /** PPTX content as ArrayBuffer/Uint8Array, or null/undefined while no file is loaded. */
  content: ArrayBuffer | Uint8Array | null | undefined;
  /** Whether editing actions are enabled. Defaults to false (view-only). */
  canEdit?: boolean;
  /** Original file path, used for autosave recovery. */
  filePath?: string;
  /** Display name for the toolbar's file-name-aware controls (e.g. title bar hosts build themselves). */
  fileName?: string;
  /**
   * Zero-based slide shown after each load, clamped into the deck, as `PowerPointViewer`'s
   * `initialSlide`. It is applied in the same render that shows the loaded deck, so slide 1 is
   * never shown first. Changing it later applies to the next load, not the current slide; use
   * the handle's `goTo` to move an open deck.
   */
  initialSlide?: number;
  /** As `PowerPointViewer`'s `googleFonts`: the Google Fonts fallback policy (off, or a self-hosted mirror). */
  googleFonts?: GoogleFontsOption;
  /**
   * As `PowerPointViewer`'s `fonts`: font files the host supplies, registered before a loaded
   * deck is shown, offered in `toolbarProps`' font pickers and embedded in the vector PDF. A
   * change applies live; the faces are removed on unmount.
   */
  fonts?: readonly HostFont[];
  /**
   * As `PowerPointViewer`'s `listConversionScope`: how far Bullets / Numbering reach from a
   * bare caret. `'paragraph'` (default, PowerPoint behaviour) changes only the caret's
   * paragraph; `'list'` (Word / Google Docs behaviour) converts the whole adjacent list when
   * the caret switches a list paragraph between bullets and numbering.
   */
  listConversionScope?: ListConversionScope;
  /**
   * As `PowerPointViewer`'s `allowExternalContent`: `false` fetches no linked
   * http(s) content, `true` allows it, either value locks the Trust Center
   * setting; unset keeps the user's choice. A change applies from the next load.
   */
  allowExternalContent?: boolean;
  /**
   * As `PowerPointViewer`'s `limits`: bounds on loading a deck (input and
   * inflated size, ZIP entries, slides, shapes); unset keeps the core
   * defaults. A change applies from the next load.
   */
  limits?: PptxLoadLimits;
  /**
   * As `PowerPointViewer`'s `presenterSession`: the host's own hand-off for
   * the audience window (deck, snapshot channel, audience page). Read once.
   */
  presenterSession?: PptxPresenterSessionOptions;
  /** Whether the built-in autosave-to-localStorage recovery timer is active. Defaults to true. */
  autosaveEnabled?: boolean;
  /** Display name used as the author for comments. */
  userName?: string;
  /** Host-supplied list of toolbar buttons/ribbon tabs to hide. */
  hiddenActions?: readonly ToolbarActionId[];
  /** Imperative handle ref, exposing the same `PowerPointViewerHandle` API `PowerPointViewer` does. */
  handle?: React$1.ForwardedRef<PowerPointViewerHandle>;
  onContentChange?: (content: Uint8Array) => void;
  onDirtyChange?: (dirty: boolean) => void;
  onActiveSlideChange?: (index: number) => void;
  onModeChange?: (mode: ViewerMode) => void;
  onZoomChange?: (zoom: number) => void;
  onSelectionChange?: (ids: string[]) => void;
  onSlideCountChange?: (count: number) => void;
  /** Fired by the toolbar's "Settings" button; the host owns rendering that dialog. */
  onOpenSettings?: () => void;
  /** Fired by the toolbar's "Header & Footer" button; the host owns rendering that panel. */
  onOpenHeaderFooter?: () => void;
  /** Fired by the toolbar's "Share" button; the host owns rendering that dialog. */
  onOpenShareDialog?: () => void;
  /**
   * Fired by the "Layout" entry of a slide's context menu in `<SlidesPane>`,
   * after that slide is made active; the host owns rendering the Layout
   * gallery (for example anchored at the click point).
   */
  onOpenLayoutGallery?: (request: SlidesPaneLayoutGalleryRequest) => void;
}
interface ViewerBuildingBlocksResult {
  /** Connection and presence state for a custom status bar, or null when disabled. */
  collaboration: CollaborationContextValue | null;
  /**
   * Effective edit permission plus connection/presence counts, in the shape
   * every binding's custom shell receives (Vue/Svelte `shellState`, Angular
   * `state()`, Vanilla `getState()`); pass it to
   * `describeCollaborationShellState` for a localised status line.
   */
  shellState: CollaborationShellState;
  /**
   * The shared `CollaborationState` of the room (`COLLABORATION_OFF` when not sharing), the
   * value `PowerPointViewer`'s `onCollaborationChange` reports, in every binding's blocks.
   */
  collaborationState: CollaborationState;
  /** Flat, self-contained props for the standalone `<Toolbar>` component. */
  toolbarProps: ToolbarProps;
  /** Flat, self-contained props for the standalone `<SlideCanvas>` component. */
  canvasProps: SlideCanvasProps;
  /**
   * Flat, self-contained props for the standalone `<SlidesPane>` component:
   * the slide thumbnail rail `PowerPointViewer` shows beside the canvas.
   * Its open state is the toolbar's sidebar toggle.
   */
  slidesPaneProps: SlidesPaneSidebarProps;
  /**
   * The effective mode, as every binding's building blocks report it: `preview` while the blocks
   * may not edit (no `canEdit`, a collaboration viewer role), otherwise the viewer's mode (`edit`,
   * `present`, `master`). `toolbarProps.mode` and `canvasProps.mode` keep the viewer's own mode.
   */
  mode: ViewerMode;
  /** True while the initial parse of `content` is in progress. */
  loading: boolean;
  /** Parse error message, or null. */
  error: string | null;
  /** Current autosave-to-localStorage recovery status. */
  autosaveStatus: AutosaveStatus;
  /**
   * PowerPoint's security bar for linked pictures and media: a deck that links them to the web
   * opens without downloading them, and a custom shell renders `<ExternalContentBar>` while
   * `barVisible`, wiring Enable Content and Close to `enable` and `close`. Enable Content only
   * redraws: nothing reloads, undo history stays, and collaborators decide for themselves.
   * `canvasProps` and `slidesPaneProps` carry `allowed` as `linkedContent`; pass it to any
   * `SlideThumbnail` the shell draws itself.
   */
  externalContent: ViewerExternalContentBar;
  /**
   * Operations and state for finishing picker, dialog and layout workflows from host-rendered
   * controls: image / media insertion, hyperlink, SmartArt and equation editing, Find / Replace
   * and layout apply / reset, plus which actions can run now. See `docs/pptx/react/hooks.md`.
   */
  actions: ViewerBuildingBlockActions;
}
declare function useViewerBuildingBlocks(input: UseViewerBuildingBlocksInput): ViewerBuildingBlocksResult;

interface UsePresenterWindowInput {
  currentSlideIndex: number;
  isPresenterMode: boolean;
  /** Raw PPTX bytes to share with the audience tab via IndexedDB. */
  content?: ArrayBuffer | Uint8Array | null;
  snapshot: PresentationSnapshot;
  /** The host's own audience-window hand-off; read once, when the hook mounts. */
  presenterSession?: PptxPresenterSessionOptions;
  /** The deck could not be handed to the audience window, which was closed. */
  onHandoffError?: (error: PresenterSessionHandoffError) => void;
}
interface UsePresenterWindowResult {
  openAudienceWindow: () => boolean;
  closeAudienceWindow: () => void;
  isAudienceWindowOpen: () => boolean;
  syncSlideToAudience: (slideIndex: number) => void;
  syncStateToAudience: (snapshot: PresentationSnapshot) => void;
  swapDisplays: () => Promise<boolean>;
}
declare function usePresenterWindow(input: UsePresenterWindowInput): UsePresenterWindowResult;
interface UseThemeSwitchingInput {
  /** Ref to the PptxHandler instance. */
  handlerRef: RefObject<PptxHandler | null>;
  /** Current parsed presentation data (null when nothing is loaded). */
  data: PptxData | null;
  /** Callback to update the presentation data after theme switch. */
  onDataChange: (newData: PptxData) => void;
  /** Optional callback fired when theme switch completes successfully. */
  onThemeChanged?: (preset: PptxThemePreset) => void;
}
interface ThemeSwitchingResult {
  /** All available built-in theme presets. */
  presets: readonly PptxThemePreset[];
  /**
   * Apply a theme preset to the current presentation.
   * Updates both the in-memory ZIP and all resolved element colours.
   */
  switchToPreset: (preset: PptxThemePreset) => Promise<void>;
  /**
   * Apply a custom colour scheme (and optional font scheme) to the
   * current presentation.
   */
  switchToCustom: (colorScheme: PptxThemeColorScheme, fontScheme?: PptxThemeFontScheme, themeName?: string) => Promise<void>;
  /**
   * Get the preset matching the current presentation theme (if any).
   * Returns undefined if the current theme does not match a built-in preset.
   */
  currentPreset: PptxThemePreset | undefined;
}
/**
 * React hook providing theme switching capabilities for the PowerPoint viewer.
 *
 * @example
 * ```tsx
 * const { presets, switchToPreset, currentPreset } = useThemeSwitching({
 *   handlerRef,
 *   data,
 *   onDataChange: setData,
 * });
 *
 * return (
 *   <div>
 *     {presets.map(preset => (
 *       <button
 *         key={preset.id}
 *         onClick={() => switchToPreset(preset)}
 *         aria-pressed={preset.id === currentPreset?.id}
 *       >
 *         {preset.name}
 *       </button>
 *     ))}
 *   </div>
 * );
 * ```
 */
declare function useThemeSwitching(input: UseThemeSwitchingInput): ThemeSwitchingResult;
/**
 * Handles named events.
 *
 * @deprecated
 * @template N
 */
declare class Observable<N> {
  /**
   * Some desc.
   * @type {Map<N, any>}
   */
  _observers: Map<N, any>;
  /**
   * @param {N} name
   * @param {function} f
   */
  on(name: N, f: Function): void;
  /**
   * @param {N} name
   * @param {function} f
   */
  once(name: N, f: Function): void;
  /**
   * @param {N} name
   * @param {function} f
   */
  off(name: N, f: Function): void;
  /**
   * Emit a named event. All registered event listeners that listen to the
   * specified name will receive the event.
   *
   * @todo This should catch exceptions
   *
   * @param {N} name The event name.
   * @param {Array<any>} args The arguments that are applied to the event listener.
   */
  emit(name: N, args: Array<any>): void;
  destroy(): void;
}
/**
 * @typedef {Object} MetaClientState
 * @property {number} MetaClientState.clock
 * @property {number} MetaClientState.lastUpdated unix timestamp
 */
/**
 * The Awareness class implements a simple shared state protocol that can be used for non-persistent data like awareness information
 * (cursor, username, status, ..). Each client can update its own local state and listen to state changes of
 * remote clients. Every client may set a state of a remote peer to `null` to mark the client as offline.
 *
 * Each client is identified by a unique client id (something we borrow from `doc.clientID`). A client can override
 * its own state by propagating a message with an increasing timestamp (`clock`). If such a message is received, it is
 * applied if the known state of that client is older than the new state (`clock < newClock`). If a client thinks that
 * a remote client is offline, it may propagate a message with
 * `{ clock: currentClientClock, state: null, client: remoteClient }`. If such a
 * message is received, and the known clock of that client equals the received clock, it will override the state with `null`.
 *
 * Before a client disconnects, it should propagate a `null` state with an updated clock.
 *
 * Awareness states must be updated every 30 seconds. Otherwise the Awareness instance will delete the client state.
 *
 * @extends {Observable<string>}
 */
declare class Awareness extends Observable<string> {
  /**
   * @param {Y.Doc} doc
   */
  constructor(doc: Y.Doc);
  doc: Y.Doc;
  /**
   * @type {number}
   */
  clientID: number;
  /**
   * Maps from client id to client state
   * @type {Map<number, Object<string, any>>}
   */
  states: Map<number, {
    [x: string]: any;
  }>;
  /**
   * @type {Map<number, MetaClientState>}
   */
  meta: Map<number, MetaClientState>;
  _checkInterval: any;
  /**
   * @return {Object<string,any>|null}
   */
  getLocalState(): {
    [x: string]: any;
  } | null;
  /**
   * @param {Object<string,any>|null} state
   */
  setLocalState(state: {
    [x: string]: any;
  } | null): void;
  /**
   * @param {string} field
   * @param {any} value
   */
  setLocalStateField(field: string, value: any): void;
  /**
   * @return {Map<number,Object<string,any>>}
   */
  getStates(): Map<number, {
    [x: string]: any;
  }>;
}
type MetaClientState = {
  clock: number;
  /**
   * unix timestamp
   */
  lastUpdated: number;
};
interface UseYjsProviderInput {
  /**
   * Collaboration config, or `undefined` when collaboration is inactive. The
   * hook is always called (React hook rules) but stays fully dormant, never
   * opening a transport, while config is absent.
   */
  config?: CollaborationConfig;
}
interface UseYjsProviderResult {
  /** Current connection status. */
  status: ConnectionStatus;
  /** The Yjs awareness instance (null until connected). */
  awareness: Awareness | null;
  /** The Yjs document (null until initialised). */
  doc: Doc | null;
  /** Local awareness client ID. */
  clientId: number | null;
  /**
   * Whether the provider completed its initial document sync. Local doc
   * writes should be gated on this so a late joiner never seeds its
   * bootstrap deck into a room whose content has not arrived yet. Websocket
   * flips it on the provider's sync event; webrtc on peer sync or after the
   * grace period (a lone fresh-room peer never receives a sync event).
   */
  synced: boolean;
  /** Why the last start failed while `status` is `error`; `null` otherwise. */
  failure: CollaborationFailure | null;
  /** Manually retry the connection after a timeout or error. */
  retry: () => void;
  /** Why sharing stopped, when an update from the room was refused (status `error`). */
  refusal: UpdateRefusalCode | null;
}
/**
 * Lazily loads `yjs` and the transport, creates a Y.Doc and provider, and
 * tracks the connection lifecycle through the shared session controller.
 * The Yjs packages are dynamically imported so they are fully tree-shaken
 * when collaboration is not enabled.
 *
 * This low-level hook owns built-in transports only. Use useCollaborativeState
 * (or the full/headless viewer) to attach a host-owned external session.
 */
declare function useYjsProvider({ config: inputConfig }: UseYjsProviderInput): UseYjsProviderResult;
interface UsePresenceTrackingInput {
  awareness: Awareness | BorrowedCollaborationAwareness | null;
  localClientId: number | null;
  userName: string;
  userColor: string;
  userAvatar?: string;
  /** Role in the session (broadcaster, viewer, or collaborator). */
  role?: string;
  canvasWidth: number;
  canvasHeight: number;
}
interface UsePresenceTrackingResult {
  /** Presence data for all remote users (excludes local). */
  remoteUsers: UserPresence[];
  /** Broadcast a partial presence update for the local user. */
  broadcastPresence: (update: Partial<Omit<UserPresence, 'clientId'>>) => void;
}
declare function usePresenceTracking({ awareness, localClientId, userName, userColor, userAvatar, role, canvasWidth, canvasHeight }: UsePresenceTrackingInput): UsePresenceTrackingResult;
interface UseCollaborativeStateInput {
  /**
   * Collaboration config, or `undefined` when collaboration is inactive. The
   * hook is always called so the surrounding provider keeps a stable React
   * tree shape; it produces a dormant value (no transport, empty presence)
   * while config is absent.
   */
  config?: CollaborationConfig;
  canvasWidth: number;
  canvasHeight: number;
}
declare function useCollaborativeState({ config: requested, canvasWidth, canvasHeight }: UseCollaborativeStateInput): CollaborationContextValue | null;
interface UseCollaborativeHistoryInput {
  /** The local user's client ID (from Yjs awareness). */
  localClientId: number | null;
  /** Standard history undo function. */
  handleUndo: () => void;
  /** Standard history redo function. */
  handleRedo: () => void;
  /** Whether undo is available. */
  canUndo: boolean;
  /** Whether redo is available. */
  canRedo: boolean;
}
interface UseCollaborativeHistoryResult {
  /** Undo the last local change. */
  handleUndo: () => void;
  /** Redo the last undone local change. */
  handleRedo: () => void;
  /** Whether undo is available. */
  canUndo: boolean;
  /** Whether redo is available. */
  canRedo: boolean;
}
declare function useCollaborativeHistory({ localClientId: _localClientId, handleUndo, handleRedo, canUndo, canRedo }: UseCollaborativeHistoryInput): UseCollaborativeHistoryResult;
interface UseYjsDocumentSyncInput {
  doc: Doc | null;
  slides: PptxSlide[];
  templateElementsBySlideId: Record<string, PptxElement[]>;
  setSlides: React.Dispatch<React.SetStateAction<PptxSlide[]>>;
  isConnected: boolean;
  isSynced?: boolean;
  config?: Pick<CollaborationConfig, 'role' | 'onWriteBack' | 'writeBackDebounceMs' | 'writeBackRetry' | 'externalSession' | 'sessionIntent'>;
  getSourceBytes?: () => Uint8Array | null;
  getSaveOptions?: () => PptxHandlerSaveOptions;
  loadVersion?: number;
  loadOrigin?: CollabLoadOrigin;
  /** External readiness owns this channel together with full-deck writes. */
  livePatcher?: CollaborationLivePatcher;
  onReadOnlyChange?: (readOnly: boolean) => void;
  /** Receives the owner's write-back status (undefined when the session ends). */
  onWriteBackStatus?: (state: CollaborationWriteBackState | undefined) => void;
  /** The room's slides replaced the open deck (a join): the binding counts it as a presentation load. */
  onRoomReplacedDeck?: () => void;
  /** The URLs this viewer plays its audio and video from, so the room can carry their bytes. */
  mediaDataUrls?: ReadonlyMap<string, string>;
}
declare function useYjsDocumentSync(input: UseYjsDocumentSyncInput): void;
interface UseBroadcastFollowerInput {
  /** The collaboration context (null when collaboration is disabled). */
  collab: CollaborationContextValue | null;
  /** Current local active slide index. */
  activeSlideIndex: number;
  /** Setter for the active slide index. */
  setActiveSlideIndex: (index: number) => void;
  /** Total number of slides (for bounds checking). */
  slideCount: number;
  /**
   * When true, auto-follow stands down (e.g. the local user is manually
   * following a specific peer via the follow bar). Defaults to false.
   */
  paused?: boolean;
}
declare function useBroadcastFollower({ collab, activeSlideIndex, setActiveSlideIndex, slideCount, paused }: UseBroadcastFollowerInput): void;
interface UseFollowModeInput {
  /** The collaboration context (null when collaboration is disabled). */
  collab: CollaborationContextValue | null;
  /** Current local active slide index. */
  activeSlideIndex: number;
  /** Setter for the active slide index. */
  setActiveSlideIndex: (index: number) => void;
  /** Total number of slides (for bounds checking). */
  slideCount: number;
}
interface UseFollowModeResult {
  /** The clientId currently being followed, or null. */
  followedClientId: number | null;
  /** Follow the given peer, or `null` to stop following. */
  followUser: (clientId: number | null) => void;
}
declare function useFollowMode({ collab, activeSlideIndex, setActiveSlideIndex, slideCount }: UseFollowModeInput): UseFollowModeResult;

/** Axis-aligned bounding box used by zoom / viewport helpers. */
type SelectionBounds = SelectionZoomBounds;
interface UseZoomViewportInput extends ViewportFitOptions {
  canvasSize: CanvasSize;
  selectedElements: PptxElement[];
  /** True when a plain drag on the slide has nothing to select and should pan (read-only view). */
  dragPans?: boolean;
  /** Id of the slide on the canvas. Showing another slide keeps the zoom and scrolls to its top-left. */
  activeSlideId?: string;
}
interface UseZoomViewportResult {
  editWrapperRef: React.RefObject<HTMLDivElement | null>;
  canvasStageRef: React.RefObject<HTMLDivElement | null>;
  canvasViewportRef: React.RefObject<HTMLDivElement | null>;
  /** Bind to a custom viewport's ref to track mounts independently of the hook owner. */
  setCanvasViewportNode?: React.RefCallback<HTMLDivElement>;
  renderScaleRef: React.MutableRefObject<number>;
  scale: number;
  setScale: (scale: number) => void;
  editorDimensions: CanvasSize | null;
  setEditorDimensions: (dims: CanvasSize | null) => void;
  fitScale: number;
  editorScale: number;
  handleZoomIn: () => void;
  handleZoomOut: () => void;
  handleResetZoom: () => void;
  handleZoomToFit: () => void;
  handleZoomToSelection: () => void;
  centerBoundsInViewport: (bounds: SelectionBounds, nextScale: number) => void;
  getCanvasPointFromClient: (clientX: number, clientY: number) => {
    x: number;
    y: number;
  } | null;
}
declare function useZoomViewport({ canvasSize, selectedElements, fitPadding, maxFitScale, dragPans, activeSlideId }: UseZoomViewportInput): UseZoomViewportResult;
type PresentationTool = PresentationPointerTool;
/** One slide-show stroke (the shared ink controller's). */
type AnnotationStroke = PresentationAnnotationStroke;
interface LaserPosition {
  x: number;
  y: number;
}
/** Annotations grouped by slide index. */
type SlideAnnotationMap = Map<number, AnnotationStroke[]>;
interface UsePresentationAnnotationsInput {
  isActive: boolean;
  /** Current slide index: used to track which slide annotations belong to. */
  activeSlideIndex: number;
  /**
   * Options > Advanced > "Show popup toolbar" (default true). When false,
   * mouse movement never auto-reveals the presentation toolbar; it can
   * still be summoned explicitly (Ctrl+M).
   */
  popupToolbarEnabled?: boolean;
}
interface UsePresentationAnnotationsResult {
  presentationTool: PresentationTool;
  /** The toolbar's tool button: arm `tool`, or disarm it when it is already armed. */
  setPresentationTool: (tool: PresentationTool) => void;
  /** Arm `tool` without toggling (pointer options, colour picks, Blackboard). */
  selectPresentationTool: (tool: PresentationTool) => void;
  penColor: string;
  setPenColor: (color: string) => void;
  highlighterColor: string;
  setHighlighterColor: (color: string) => void;
  annotationStrokes: AnnotationStroke[];
  currentStroke: AnnotationStroke | null;
  laserPosition: LaserPosition | null;
  toolbarVisible: boolean;
  setToolbarVisible: (visible: boolean) => void;
  /**
   * Whether ink markup is drawn (PowerPoint's Ctrl+M). Hiding it keeps the
   * strokes so they can be shown again, or kept on exit.
   */
  inkMarkupVisible: boolean;
  setInkMarkupVisible: (visible: boolean) => void;
  handlePointerDown: (x: number, y: number) => void;
  handlePointerMove: (x: number, y: number) => void;
  handlePointerUp: () => void;
  handleLaserMove: (x: number, y: number) => void;
  handleLaserLeave: () => void;
  clearAnnotations: () => void;
  eraseAtPoint: (x: number, y: number) => void;
  /** All annotations across all slides (for persistence on exit). */
  allSlideAnnotations: SlideAnnotationMap;
  /** Whether any annotations exist across all slides. */
  hasAnyAnnotations: boolean;
  /** Clear all annotations across all slides. */
  clearAllAnnotations: () => void;
}
declare function usePresentationAnnotations(input: UsePresentationAnnotationsInput): UsePresentationAnnotationsResult;
interface SheetDismissDragHandlers {
  onPointerDown: (e: React$1.PointerEvent) => void;
  onPointerMove: (e: React$1.PointerEvent) => void;
  onPointerUp: (e: React$1.PointerEvent) => void;
  onPointerCancel: (e: React$1.PointerEvent) => void;
}
interface SheetDismissDrag {
  /** Current downward drag offset in px (0 when not dragging). */
  dragY: number;
  /** True while a pointer drag is in progress. */
  dragging: boolean;
  /** Spread onto the drag handle / header to make a bottom sheet swipe-dismissable. */
  handlers: SheetDismissDragHandlers;
}
/**
 * Shared drag-to-dismiss logic for mobile bottom sheets. Dragging the grab
 * region down past `threshold` px invokes `onClose`; anything less snaps back.
 *
 * Centralising this keeps every sheet (menu, slides, inspector/format,
 * comments) consistent: previously only the `MobileSheet`-based sheets could
 * be swiped closed while the inspector's handle was purely decorative.
 */
declare function useSheetDismissDrag(onClose: () => void, threshold?: number): SheetDismissDrag;
interface ModalDismissDragHandlers {
  onPointerDown: (e: React$1.PointerEvent) => void;
  onPointerMove: (e: React$1.PointerEvent) => void;
  onPointerUp: (e: React$1.PointerEvent) => void;
  onPointerCancel: (e: React$1.PointerEvent) => void;
}
interface ModalDismissDrag {
  /** Spread onto the panel element to follow the drag and snap back. */
  panelStyle: React$1.CSSProperties | undefined;
  /** Spread onto the header / title bar to make the dialog swipe-dismissable. */
  handlers: ModalDismissDragHandlers;
}
/**
 * Swipe-down-to-dismiss for centered modal dialogs. Mirrors the bottom-sheet
 * gesture but tuned for dialogs:
 *  - touch/pen only — a desktop mouse never starts a drag, so click/select on
 *    the header is unaffected;
 *  - drags that begin on an interactive control (the × close button, inputs,
 *    links) are ignored so those keep working;
 *  - dragging the header down past `threshold` px invokes `onClose`.
 */
declare function useModalDismissDrag(onClose: () => void, threshold?: number): ModalDismissDrag;
interface UseLoadContentInput {
  content: ArrayBuffer | Uint8Array | null | undefined;
  previewRoot?: React.RefObject<HTMLElement | null>;
  clearSelection: () => void;
  history: EditorHistoryResult;
  setSlides: React.Dispatch<React.SetStateAction<PptxSlide[]>>;
  setTemplateElementsBySlideId: React.Dispatch<React.SetStateAction<Record<string, PptxElement[]>>>;
  mediaDataUrls: Map<string, string>;
  setCanvasSize: React.Dispatch<React.SetStateAction<CanvasSize>>;
  /** Seeds the EMU `p:sldSz` that a save persists (see `ViewerCoreState.slideSizeEmu`). */
  setSlideSizeEmu: React.Dispatch<React.SetStateAction<SlideSizeEmu | undefined>>;
  setHeaderFooter: React.Dispatch<React.SetStateAction<PptxHeaderFooter>>;
  setFirstSlideNumber: React.Dispatch<React.SetStateAction<number | undefined>>;
  setLayoutOptions: React.Dispatch<React.SetStateAction<Array<{
    path: string;
    name: string;
  }>>>;
  setSlideMasters: React.Dispatch<React.SetStateAction<PptxSlideMaster[]>>;
  setModernCommentAuthors: React.Dispatch<React.SetStateAction<PptxModernCommentAuthor[]>>;
  /** Seeds the "Recent Colors" row (`p:clrMru`) every colour picker shares. */
  setRecentColors: React.Dispatch<React.SetStateAction<string[]>>;
  setTheme: React.Dispatch<React.SetStateAction<PptxTheme | undefined>>;
  setTableStyleMap: React.Dispatch<React.SetStateAction<ParsedTableStyleMap | undefined>>;
  setTableStylesDefaultId: React.Dispatch<React.SetStateAction<string | undefined>>;
  setTableStylesToDelete: React.Dispatch<React.SetStateAction<string[]>>;
  setThemeOptions: React.Dispatch<React.SetStateAction<PptxThemeOption[]>>;
  setCustomShows: React.Dispatch<React.SetStateAction<PptxCustomShow[]>>;
  /**
   * Seeds the running show from `p:showPr/p:custShow/@id`, so a deck authored
   * to open into a custom show plays that subset instead of the whole deck.
   * A later manual pick still wins: this only fires on load.
   */
  setActiveCustomShowId: React.Dispatch<React.SetStateAction<string | null>>;
  setSections: React.Dispatch<React.SetStateAction<PptxSection[]>>;
  setPresentationProperties: React.Dispatch<React.SetStateAction<PptxPresentationProperties>>;
  setViewProperties: React.Dispatch<React.SetStateAction<PptxViewProperties | undefined>>;
  setNotesMaster: React.Dispatch<React.SetStateAction<PptxNotesMaster | undefined>>;
  setHandoutMaster: React.Dispatch<React.SetStateAction<PptxHandoutMaster | undefined>>;
  setNotesCanvasSize: React.Dispatch<React.SetStateAction<CanvasSize | undefined>>;
  setCustomProperties: React.Dispatch<React.SetStateAction<PptxCustomProperty[]>>;
  setTagCollections: React.Dispatch<React.SetStateAction<PptxTagCollection[]>>;
  setCoreProperties: React.Dispatch<React.SetStateAction<PptxCoreProperties | undefined>>;
  setAppProperties: React.Dispatch<React.SetStateAction<PptxAppProperties | undefined>>;
  setEmbeddedFonts: React.Dispatch<React.SetStateAction<PptxEmbeddedFont[]>>;
  setActiveSlideIndex: React.Dispatch<React.SetStateAction<number>>;
  setHasMacros: React.Dispatch<React.SetStateAction<boolean>>;
  /** The deck's digital signatures with their verified state; reset on every load. */
  setSignatures: React.Dispatch<React.SetStateAction<SignatureSummary | undefined>>;
  setGuides: React.Dispatch<React.SetStateAction<Array<{
    id: string;
    axis: 'h' | 'v';
    position: number;
  }>>>;
  /** Whether the loaded deck recommends opening read-only (`p:modifyVerifier` / "Mark as Final"). */
  setReadOnlyRecommendation: React.Dispatch<React.SetStateAction<ReadOnlyRecommendation>>;
  /**
   * The deck's raw `p:modifyVerifier`, kept alongside the recommendation
   * above so the read-only banner's password prompt can check a candidate
   * password against it (`checkModifyPassword`, `pptx-viewer-shared`).
   */
  setModifyVerifier: React.Dispatch<React.SetStateAction<PptxModifyVerifier | undefined>>;
  /** Deck + slide compatibility-warning toast stack for this load. */
  setCompatToasts: React.Dispatch<React.SetStateAction<CompatibilityWarningToast[]>>;
  setLoading: React.Dispatch<React.SetStateAction<boolean>>;
  /** Webfont download progress while the load waits for the deck's fonts, `null` when not shown. */
  setFontProgress?: React.Dispatch<React.SetStateAction<DeckWebfontProgress | null>>;
  /** Host `googleFonts` prop: the load waits for the faces it serves. Read through a ref. */
  googleFonts?: GoogleFontsOption;
  /**
   * The viewer's host fonts (`useHostFonts`), read when the deck's webfonts are prepared: the
   * loaded deck is shown only once they are registered (bounded wait, `prepareDeckWebfonts`).
   */
  hostFonts?: {
    readonly current: PptxHostFonts | null;
  };
  setError: React.Dispatch<React.SetStateAction<string | null>>;
  setIsDirty: React.Dispatch<React.SetStateAction<boolean>>;
  setIsEncrypted: React.Dispatch<React.SetStateAction<boolean>>;
  /**
   * Called after a parse fully applies to viewer state (setSlides & co.).
   * Collaboration uses this to re-adopt the shared doc's slides when a local
   * load lands mid-session and would otherwise clobber remotely-synced state.
   */
  onContentApplied?: () => void;
  /**
   * File > Options > Trust Center > "Allow external content". Forwarded to
   * `PptxHandler.load` as `allowExternalImages`; core defaults this to
   * `false` (drop `http(s)://` image sources) regardless of what this flag
   * says unless it is passed through explicitly.
   */
  allowExternalImages?: boolean;
  /**
   * Host `initialSlide` prop: the zero-based slide shown after each load,
   * clamped by the shared `resolveInitialSlideIndex`. Read through a ref, so
   * changing it never reloads the deck; it applies on the next load.
   */
  initialSlide?: number;
  /**
   * Host `limits` prop, passed to `PptxHandler.load`; unset keeps the core
   * defaults. Read through a ref like `initialSlide`, so a new object never
   * reloads the deck; it applies on the next load.
   */
  limits?: PptxLoadLimits;
}
interface UseLoadContentResult {
  handlerRef: React.MutableRefObject<PptxHandler | null>;
}
declare function useLoadContent({ content, previewRoot, clearSelection, history, setSlides, setTemplateElementsBySlideId, mediaDataUrls, setCanvasSize, setSlideSizeEmu, setHeaderFooter, setFirstSlideNumber, setLayoutOptions, setSlideMasters, setModernCommentAuthors, setRecentColors, setTheme, setTableStyleMap, setTableStylesDefaultId, setTableStylesToDelete, setThemeOptions, setCustomShows, setActiveCustomShowId, setSections, setPresentationProperties, setViewProperties, setNotesMaster, setHandoutMaster, setNotesCanvasSize, setCustomProperties, setTagCollections, setCoreProperties, setAppProperties, setEmbeddedFonts, setActiveSlideIndex, setHasMacros, setSignatures, setGuides, setReadOnlyRecommendation, setModifyVerifier, setCompatToasts, setLoading, setFontProgress, googleFonts, hostFonts, setError, setIsDirty, setIsEncrypted, onContentApplied, allowExternalImages, initialSlide, limits }: UseLoadContentInput): UseLoadContentResult;
declare function usePointerHandlers(input: UsePointerHandlersInput): void;
interface UseSerializeInput {
  slides: PptxSlide[];
  /** Separated master/layout (template) elements, merged back at save time. */
  templateElementsBySlideId: Record<string, PptxElement[]>;
  activeSlideIndex: number;
  editTemplateMode?: boolean;
  masterViewTarget?: MasterViewTarget | null;
  /** The pixel canvas the raw Slide Size W/H inputs edit. */
  canvasSize: CanvasSize;
  /**
   * The EMU `p:sldSz` the viewer is holding (seeded on load, replaced by a
   * preset/orientation pick). Passed with `canvasSize` to
   * `resolveSlideSizeSelection`, which keeps the EMU whenever the two still
   * agree so a preset survives the save, and takes the pixels when the user
   * has typed into the raw inputs.
   */
  slideSizeEmu?: SlideSizeEmu | undefined;
  firstSlideNumber?: number | undefined;
  guides: Array<{
    id: string;
    axis: 'h' | 'v';
    position: number;
  }>;
  headerFooter: PptxHeaderFooter;
  presentationProperties: PptxPresentationProperties;
  /**
   * `ppt/viewProps.xml` (grid/snap/guides toggles, grid spacing). Optional so
   * existing callers/tests that construct this input directly keep compiling;
   * omitting it (or passing `undefined`) reproduces the PRE-EXISTING bug this
   * field fixes: core falls back to `this.loadedViewProperties` (the file as
   * it was FIRST opened) whenever the caller does not pass `viewProperties`
   * explicitly, so every session change to the View-ribbon toggles was
   * silently dropped. `useContentLifecycle` always passes `state.viewProperties`.
   */
  viewProperties?: PptxViewProperties | undefined;
  /** Parsed `ppt/tableStyles.xml` map, edited via the table style editor. */
  tableStyleMap?: ParsedTableStyleMap | undefined;
  /** `<a:tblStyleLst @def>` default style GUID. */
  tableStylesDefaultId?: string | undefined;
  /** Style GUIDs deleted via the table style editor, pending removal on save. */
  tableStylesToDelete?: string[];
  customShows: Array<{
    id: string;
    name: string;
    slideRIds: string[];
  }>;
  sections: PptxSection[];
  coreProperties: PptxCoreProperties | undefined;
  appProperties: PptxAppProperties | undefined;
  customProperties: PptxCustomProperty[];
  tagCollections: PptxTagCollection[];
  /**
   * The slide masters and their layouts, as View > Slide Master left them.
   *
   * Required, not optional: this was the one save option React never passed,
   * and core rewrites a master or layout part only for the ones the caller
   * hands back. Every master-view edit therefore showed on screen and was
   * dropped by the save - a deleted master shape came back on reload, and a
   * master background reverted to white. The other four bindings pass it.
   * Core compares each part against the element list parsed at load and
   * rewrites only what actually changed, so passing the whole array on every
   * save costs an untouched deck nothing.
   */
  slideMasters: PptxSlideMaster[];
  notesMaster: PptxNotesMaster | undefined;
  handoutMaster: PptxHandoutMaster | undefined;
  handlerRef: React$1.RefObject<PptxHandler | null>;
  /** While a gallery hover preview shows, the real slides to serialize instead of `slides`. */
  heldDeckRef?: React$1.RefObject<{
    slides: PptxSlide[];
    templateElementsBySlideId: Record<string, PptxElement[]>;
  } | undefined>;
  inlineEditingElementIdRef: React$1.MutableRefObject<string | null>;
  inlineEditingTextRef: React$1.MutableRefObject<string>;
  inlineEditingSnapshotRef?: React$1.MutableRefObject<InlineTextEditSnapshot | undefined>;
  inlineEditingReaderRef?: React$1.MutableRefObject<PendingInlineEditReader | undefined>;
  transformCommittedText?: (text: string, previous?: string) => string;
  password?: string;
  /**
   * File > Fonts > "Embed fonts in the file". `false` passes
   * `embeddedFontList: null`, which strips `p:embeddedFontLst`, the `/font`
   * relationships and the `.fntdata` parts; `true` (the default) leaves core to
   * re-embed whatever the deck arrived with. Before this the toggle reached no
   * save call at all and the saved bytes were identical either way.
   */
  embedFonts?: boolean;
  /**
   * Why these bytes are being produced. Defaults to `'user-file'` (Save, Save
   * As, Export, the imperative `getContent()`), which honours `password`.
   * `'recovery-snapshot'` is for bytes the viewer reads back itself - the
   * autosave snapshot and the re-serialise-then-reload cycle - and is always
   * plaintext, because nothing on the way back in can supply the password.
   * See `deck-save-encryption` in `pptx-viewer-shared` for the full rationale
   * and the privacy tradeoff it accepts.
   */
  purpose?: DeckSavePurpose;
}
/**
 * Serialise the live deck. `format` is the container to write (`pptx` when
 * omitted; `ppsx`/`pptm`/... for Save As). Every save path in the binding
 * (Save, Save As, `getContent()`, autosave, the theme-apply round trip) goes
 * through this ONE function so they cannot drift: Save As used to hand-build
 * its own options object and left out `viewProperties`, the table-style map
 * and `embedFonts`, so a table style edited in the inspector reached the
 * imperative `getContent()` bytes and NOT the file the user downloaded.
 */
type SerializeSlides = (format?: PptxSaveFormat) => Promise<Uint8Array | null>;
declare function useSerialize(input: UseSerializeInput): SerializeSlides;
interface UseExportHandlersInput {
  slides: PptxSlide[];
  /** Separated master/layout (template) elements, merged back at save time. */
  templateElementsBySlideId: Record<string, PptxElement[]>;
  activeSlide: PptxSlide | undefined;
  activeSlideIndex: number;
  filePath: string | undefined;
  /** Host `storage` prop: Save / Save As go to `storage.save()` instead of a download. */
  storage?: DocumentStorage | undefined;
  /** A Save / Save As failed (serialising, or the host's storage rejected). */
  onSaveError?: ((error: unknown) => void) | undefined;
  canvasStageRef: RefObject<HTMLDivElement | null>;
  setActiveSlideIndex: Dispatch<SetStateAction<number>>;
  /**
   * The binding's one user-facing serialiser (`useSerialize`), which Save As
   * calls with the chosen output format. Save As no longer assembles its own
   * save options, so it cannot drift from Save again.
   */
  serializeSlides: SerializeSlides;
  /** Presentation-level state carried into the deck-JSON export document. */
  headerFooter: PptxHeaderFooter;
  presentationProperties: PptxPresentationProperties;
  customShows: Array<{
    id: string;
    name: string;
    slideRIds: string[];
  }>;
  sections: PptxSection[];
  coreProperties: PptxCoreProperties | undefined;
  appProperties: PptxAppProperties | undefined;
  customProperties: PptxCustomProperty[];
  tagCollections: PptxTagCollection[];
  notesMaster: PptxNotesMaster | undefined;
  notesCanvasSize?: CanvasSize | undefined;
  handoutMaster: PptxHandoutMaster | undefined;
  /** Live theme, carried into the deck-JSON export document. */
  theme: PptxTheme | undefined;
  /** Slide canvas size in CSS pixels, carried into the deck-JSON export. */
  canvasSize: CanvasSize;
  /** The EMU `p:sldSz` the viewer holds, for the deck-JSON export's slide size. */
  slideSizeEmu?: SlideSizeEmu | undefined;
  /**
   * File > Options > Advanced > "Image Size and Quality"
   * (`resolveImageResolutionScale`), the raster-scale multiplier for PNG/PDF
   * export and copy-slide-as-image. Defaults to 2 (the pre-existing hardcoded
   * behavior) when omitted.
   */
  imageExportScale?: number;
  /**
   * The raw `resolveImageResolutionScale(viewerOptions)` multiplier (1 at the
   * default "High fidelity" preset), fed into the shared
   * `resolveExportCaptureDecision` for GIF/video capture scale. Distinct from
   * `imageExportScale` (which already has the PNG/PDF 2x baseline folded in):
   * GIF/video derive their own baseline from this via the shared decision
   * function instead of reusing `imageExportScale` outright, so a future
   * GIF/video-specific baseline change only touches that one function.
   * Defaults to 1 when omitted.
   */
  imageResolutionScale?: number;
  /** File > Options > Advanced > Save as PDF (vector pages or pictures, hidden slides). */
  pdfExportSettings?: PdfExportSettings;
  /** Where File > Export > PDF mounts its options dialog (the viewer root, for the theme). */
  pdfExportContainerRef?: RefObject<HTMLElement | null> | undefined;
  /** Shows the PDF approximation notice in the viewer's toast stack. */
  notifyPdfExport?: ((toast: CompatibilityWarningToast) => void) | undefined;
  /** Dismiss an earlier PDF approximation notice when a later export is clean. */
  dismissPdfExportNotice?: ((id: string) => void) | undefined;
  /** The host's `onPdfExportReport`: what a vector PDF export approximated. */
  onPdfExportReport?: ((result: VectorPdfExportResult) => void) | undefined;
  /** The viewer's host fonts (`useHostFonts`): the vector PDF embeds their files. */
  hostFonts?: {
    readonly current: PptxHostFonts | null;
  } | undefined;
}
interface ExportHandlersResult {
  handleExportPng: () => Promise<void>;
  handleExportPdf: () => Promise<void>;
  handleExportNotesPdf: () => Promise<void>;
  handleCopySlideAsImage: () => Promise<void>;
  handleExportVideo: () => Promise<void>;
  handleExportGif: () => Promise<void>;
  handleExportJson: () => void;
  /**
   * Writes `format`. `reason` is the command that ran (Save As by default); resolves false when
   * nothing was saved (no deck yet, or the save or the host's storage failed).
   */
  handleSaveAsFormat: (format: PptxSaveFormat, reason?: DocumentSaveReason) => Promise<boolean | void>;
  /** File > Save: writes `.pptx`, reported to host storage as `save`. */
  handleSave: () => void;
  handleSaveAsPptx: () => void;
  handleSaveAsPpsx: () => void;
  handleSaveAsPptm: () => void;
  handleSaveAsPpt: () => void;
  handleCancelExport: () => void;
  exportModalOpen: boolean;
  exportModalTitle: string;
  exportProgress: number;
  exportStatusMessage: string;
}
declare function useExportHandlers(input: UseExportHandlersInput): ExportHandlersResult;
interface UsePrintHandlersInput {
  /** The editable slides (template elements partitioned out, as the viewer state holds them). */
  slides: PptxSlide[];
  activeSlideIndex: number;
  canvasStageRef: RefObject<HTMLDivElement | null>;
  setActiveSlideIndex: React.Dispatch<React.SetStateAction<number>>;
  /** Slide size in CSS pixels: the vector slides are exported at it. */
  canvasSize: CanvasSize;
  /**
   * The layout and master elements partitioned out of each slide, merged back
   * for the vector export and the outline (`buildSaveSlides`).
   */
  templateElementsBySlideId?: Record<string, PptxElement[]>;
  /** The deck's handout master, painted on every handouts page. */
  handoutMaster?: PptxHandoutMaster;
  /** @deprecated Pass `canvasSize` and `handoutMaster`; only its `handoutMaster` is still read. */
  pptxData?: PptxData;
}
interface PrintHandlersResult {
  handlePrint: () => void;
  handlePrintWithSettings: (settings: PrintSettings) => Promise<void>;
  handlePrintSvg: (settings: PrintSettings) => Promise<void>;
  isPrintDialogOpen: boolean;
  setIsPrintDialogOpen: React.Dispatch<React.SetStateAction<boolean>>;
}
declare function usePrintHandlers(input: UsePrintHandlersInput): PrintHandlersResult;
interface UseThemeHandlersInput {
  handlerRef: RefObject<PptxHandler | null>;
  setTheme: React.Dispatch<React.SetStateAction<Record<string, unknown> | null>>;
  setSlideMasters: React.Dispatch<React.SetStateAction<Array<Record<string, unknown>>>>;
  slideMasters: Array<Record<string, unknown>>;
  /** The deck's theme parts as loaded; an undo back to the loaded theme restores its name. */
  themeOptions?: PptxThemeOption[];
  history: EditorHistoryResult;
  /** The live slides, which a theme applied by path re-themes in place. */
  slides: PptxSlide[];
  /** Current live slides, re-coloured in place on a scheme-colour change. */
  setSlides: React.Dispatch<React.SetStateAction<PptxSlide[]>>;
  /**
   * Master/layout elements rendered as a separate per-slide overlay layer
   * (`slide.elements` does not include them), re-coloured in place alongside
   * `slides` so a scheme-colour change doesn't leave inherited background
   * shapes painted with the old scheme until a full reload.
   */
  templateElementsBySlideId: Record<string, PptxElement[]>;
  setTemplateElementsBySlideId: React.Dispatch<React.SetStateAction<Record<string, PptxElement[]>>>;
  /** Current theme, used to derive the previous colour map for re-resolution. */
  theme: PptxTheme | undefined;
  /**
   * Force the history stack to capture the next slides change so an in-place
   * theme re-colour lands as a single undoable entry (mirrors the AI path).
   */
  bumpHistory: () => void;
}
interface ThemeHandlersResult {
  handleApplyThemeEdit: (edit: ThemeEditorEdit) => Promise<void>;
  handleApplyTheme: (themePath: string, applyToAllMasters: boolean) => Promise<void>;
  /** `previous` is the scheme being replaced, when it is newer than the last render. */
  handleUpdateThemeColorScheme: (colorScheme: PptxThemeColorScheme, previous?: PptxThemeColorScheme) => Promise<void>;
  /** `previous` is the scheme being replaced, when it is newer than the last render. */
  handleUpdateThemeFontScheme: (fontScheme: PptxThemeFontScheme, previous?: PptxThemeFontScheme) => Promise<void>;
  handleUpdateThemeName: (name: string) => Promise<void>;
  handleApplyThemeToPresentation: () => Promise<void>;
  handleApplyThemeData: (colorScheme: PptxThemeColorScheme, fontScheme: PptxThemeFontScheme, themeName?: string) => Promise<void>;
  /** Undo or redo crossed a theme change: put that theme back (see `useEditorHistory`). */
  handleRestoreHistoryTheme: (theme: HistoryTheme) => Promise<void>;
  handleSetTemplateBackground: (path: string, backgroundColor: string | undefined) => void;
  handleGetTemplateBackgroundColor: (path: string) => string | undefined;
  /** Return theme parts discovered in the loaded PPTX archive. */
  handleGetAvailableThemes: () => Promise<PptxThemeOption[]>;
  /**
   * Switch every slide master to an existing theme part by its archive path, in place, as one
   * undo step.
   */
  handleSwitchTheme: (themePath: string) => Promise<void>;
}
declare function useThemeHandlers(input: UseThemeHandlersInput): ThemeHandlersResult;
interface UsePropertyHandlersInput {
  slides: PptxSlide[];
  activeSlideIndex: number;
  canvasSize: CanvasSize;
  setContent: React.Dispatch<React.SetStateAction<ArrayBuffer | Uint8Array | null>>;
  setPresentationProperties: React.Dispatch<React.SetStateAction<PptxPresentationProperties>>;
  setCoreProperties: React.Dispatch<React.SetStateAction<PptxCoreProperties | null>>;
  setAppProperties: React.Dispatch<React.SetStateAction<PptxAppProperties | null>>;
  setCustomProperties: React.Dispatch<React.SetStateAction<PptxCustomProperty[]>>;
  setSlides: React.Dispatch<React.SetStateAction<PptxSlide[]>>;
  setIsDirty: React.Dispatch<React.SetStateAction<boolean>>;
  ops: ElementOperations;
  history: EditorHistoryResult;
  /** The host's `onPropertiesChange`: the fields a document-properties edit changed. */
  onPropertiesChange?: ((updates: Partial<PptxCoreProperties>) => void) | undefined;
  /** The host's `onNotesUpdate`: the new speaker-notes text of the active slide. */
  onNotesUpdate?: ((notes: string) => void) | undefined;
  /** Whether a deck opened for Compare may reference linked http(s) content (default off). */
  allowExternalImages?: boolean;
}
interface PropertyHandlersResult {
  handleUpdateNotes: (text: string, segments?: TextSegment[]) => void;
  handleUpdateSlide: (updates: Partial<PptxSlide>) => void;
  handleUpdateTransition: (updates: Partial<PptxSlideTransition>) => void;
  handleUpdatePresentationProperties: (updates: Partial<PptxPresentationProperties>) => void;
  handleUpdateCoreProperties: (updates: Partial<PptxCoreProperties>) => void;
  handleUpdateAppProperties: (updates: Partial<PptxAppProperties>) => void;
  handleUpdateCustomProperties: (next: PptxCustomProperty[]) => void;
  handleRestoreVersion: (versionData: Uint8Array) => void;
  handleCompare: () => Promise<void>;
  handleAcceptSlide: (di: number) => void;
  handleRejectSlide: (di: number) => void;
  handleAcceptAllSlides: () => void;
  isVersionHistoryOpen: boolean;
  setIsVersionHistoryOpen: React.Dispatch<React.SetStateAction<boolean>>;
  isComparePanelOpen: boolean;
  setIsComparePanelOpen: React.Dispatch<React.SetStateAction<boolean>>;
  compareResult: CompareResult | null;
  usedFontFamilies: string[];
}
declare function usePropertyHandlers(input: UsePropertyHandlersInput): PropertyHandlersResult;
interface UseDerivedSlideStateInput {
  slides: PptxSlide[];
  sections: Array<{
    id: string;
    name: string;
    collapsed?: boolean;
    color?: string;
  }>;
  customShows: Array<{
    id: string;
    name: string;
    slideRIds: string[];
  }>;
  activeCustomShowId: string | null;
  /**
   * `p:showPr`, read for `resolveAuthoredSlideRange` so a deck authored to
   * open into a `p:sldRg` range (`showSlidesMode === 'range'`) presents only
   * that range when no custom show is active.
   */
  presentationProperties: Pick<PptxPresentationProperties, 'showSlidesMode' | 'showSlidesFrom' | 'showSlidesTo'>;
  mode: ViewerMode;
  activeLayout: PptxSlideLayout | undefined;
  activeMaster: PptxSlideMaster | undefined;
  /**
   * `PptxData.viewProperties.gridSpacing` (from `ppt/viewProps.xml`), NOT
   * `presentationProperties.gridSpacing`: `p:gridSpacing` lives under
   * `p:viewPr`, and a real PowerPoint file never populates it under
   * `p:presentationPr`, so reading the latter always yields the fallback.
   */
  documentGridSpacing: {
    cx: number;
  } | undefined;
}
interface DerivedSlideState {
  gridSpacingPx: number;
  visibleSlideIndexes: number[];
  slideSectionGroups: SlideSectionGroup[];
  masterPseudoSlide: PptxSlide | undefined;
  /**
   * The `p:showPr/p:sldRg` range the deck is authored to open into, resolved
   * to 0-based indexes (or `undefined` outside range mode). Forwarded to
   * `nextPresentedSlide` calls (presenter rail, mobile presenter view) so a
   * "coming up next" preview never shows a slide outside the authored range.
   */
  authoredRange: AuthoredSlideRange | undefined;
}
declare function useDerivedSlideState(input: UseDerivedSlideStateInput): DerivedSlideState;
interface UseAnnotationHandlersInput {
  mode: ViewerMode;
  presentation: UsePresentationModeResult;
  annotations: UsePresentationAnnotationsResult;
  history: EditorHistoryResult;
  setMode: React.Dispatch<React.SetStateAction<ViewerMode>>;
  setSlides: React.Dispatch<React.SetStateAction<PptxSlide[]>>;
  /**
   * Options > Advanced > "Prompt to keep ink annotations when exiting"
   * (default true). When false, exiting a slide show with annotations
   * skips the dialog and keeps them silently.
   */
  promptKeepInkAnnotations?: boolean;
}
interface AnnotationHandlersResult {
  showKeepAnnotationsDialog: boolean;
  handleSetMode: (nextMode: ViewerMode) => void;
  handleKeepAnnotations: () => void;
  handleDiscardAnnotations: () => void;
  handleEnterPresenterView: () => void;
  handleEnterRehearsalMode: () => void;
}
declare function useAnnotationHandlers(input: UseAnnotationHandlersInput): AnnotationHandlersResult;
interface UseRecoveryDetectionInput {
  filePath: string | undefined;
  /** Public document name rendered in the recovery message. */
  fileName?: string;
  loading: boolean;
  error: string | null;
  slideCount: number;
  dirty?: boolean;
  /**
   * Whether the host permits autosave (the shared `resolveAutosaveActivation`
   * ceiling). A host that passed `autosave={false}` is never offered snapshots
   * an earlier configuration left behind. Defaults to true.
   */
  autosaveAllowed?: boolean;
  /** Host storage; the snapshot is read from its recovery methods when it has them. */
  storage?: DocumentStorage;
  /** Called with the stored record when a recovery snapshot is offered (the host's `onAutosaveRecovery`). */
  onOffered?: ((record: AutosaveRecord) => void) | undefined;
  /** Load the recovered bytes into the viewer. */
  onRestore?: (bytes: Uint8Array) => void;
  /** Legacy behaviour: also open the Version History panel when one is found. */
  openVersionHistory?: () => void;
}
interface UseRecoveryDetectionResult {
  /** What the dialog should say, or null when there is nothing to offer. */
  prompt: AutosaveRecoveryPrompt | null;
  /** Accept: load the snapshot and close. */
  restore: () => void;
  /** Decline: drop the snapshot and close. */
  discard: () => void;
  /** The destructive delete is still pending. */
  discarding: boolean;
}
declare function useRecoveryDetection(input: UseRecoveryDetectionInput): UseRecoveryDetectionResult;
interface UsePresentationSetupInput {
  mode: ViewerMode;
  slides: PptxSlide[];
  /**
   * Master/layout shapes painted beneath each slide, by slide id (see `usePresentationMode`).
   * Required: without them a Morph quietly leaves those shapes out.
   */
  templateElementsBySlideId: Record<string, PptxElement[]>;
  visibleSlideIndexes: number[];
  /**
   * The slide canvas size (px), in the same unit the elements' own
   * `x`/`y`/`width`/`height` are authored in. Threaded to `useAnimationPlayback`
   * so a `p:anim` formula that needs the animated shape's real box (e.g. Grow
   * And Turn's `-#ppt_w/2` fly-in) can be resolved instead of falling back.
   */
  canvasSize?: {
    width: number;
    height: number;
  };
  /** The deck's resolved theme colour map, for a scheme-colour (`a:schemeClr`) animation stop. */
  themeColorMap?: Readonly<Record<string, string>>;
  activeSlideIndex: number;
  containerRef: React.RefObject<HTMLElement | null>;
  /** Raw PPTX bytes: forwarded to audience window for content sharing. */
  content?: ArrayBuffer | Uint8Array | null;
  mediaDataUrls: Map<string, string>;
  /**
   * Whether this viewer allows the deck's linked content (`externalContent.allowed`). A
   * linked sound plays only when it does.
   */
  linkedContent?: boolean;
  presentationProperties: {
    loopContinuously?: boolean;
    showType?: string;
    showWithAnimation?: boolean;
    advanceMode?: 'manual' | 'useTimings';
  };
  setMode: React.Dispatch<React.SetStateAction<ViewerMode>>;
  setActiveSlideIndex: React.Dispatch<React.SetStateAction<number>>;
  setSlides: React.Dispatch<React.SetStateAction<PptxSlide[]>>;
  history: EditorHistoryResult;
  /** Custom shows defined in the presentation, for `ppaction://customshow`. */
  customShows?: Array<{
    id: string;
    name: string;
    slideRIds: string[];
  }>;
  /** The custom show currently driving the show order, if any. */
  activeCustomShowId?: string | null;
  /** Switch the active custom show (does not itself navigate). */
  onSetActiveCustomShowId?: (id: string | null) => void;
  /** Options > Advanced > "End with black slide" (default true). */
  endWithBlackSlide?: boolean;
  /**
   * Options > Advanced > "Show a mosaic effect for Pixelate transitions"
   * (default false, matching PowerPoint's own instant-swap behaviour for
   * `p:animEffect/@filter="pixelate"`). See `resolveFilterEffect`'s doc in
   * `pptx-viewer-shared`'s `animation-filter-effects.ts`.
   */
  pixelateMosaicAnimation?: boolean;
  /**
   * Options > Advanced > "Prompt to keep ink annotations when exiting"
   * (default true). When false, exits skip the keep/discard dialog.
   */
  promptKeepInkAnnotations?: boolean;
  /** Options > Advanced > "Show popup toolbar" (default true). */
  popupToolbarEnabled?: boolean;
  /**
   * Show or hide live captions. PowerPoint toggles them on a bare `J` during a
   * show, and the shared slide-show keymap resolves that key for every binding;
   * without this callback the key is mapped and then lands nowhere.
   */
  onToggleSubtitles?: () => void;
  /** `ppaction://program`: push a non-blocking "cannot launch this" notice. */
  onAddRunProgramNotice?: (notice: RunProgramNotice) => void;
  /** The host's own audience-window hand-off (`presenterSession` prop); read once on mount. */
  presenterSession?: PptxPresenterSessionOptions;
  /** The deck could not be handed to the audience window, which was closed. */
  onPresenterSessionError?: (error: PresenterSessionHandoffError) => void;
}
interface PresentationSetupResult {
  presentation: UsePresentationModeResult;
  annotations: UsePresentationAnnotationsResult;
  actionSoundHandlerRef: React.MutableRefObject<PptxHandler | null>;
  /**
   * Wire the caller's own exit-mode handler (typically
   * `useAnnotationHandlers`'s `handleSetMode`) so keyboard/end-of-show exits
   * (Escape, the timed end-of-show advance) share the exact same
   * keep/discard-ink-annotations dialog as the toolbar's exit button,
   * instead of a second, independently-diverging implementation. Safe to
   * call on every render (a plain ref write); the handler is only read
   * later, from the async keyboard/timer callbacks below.
   */
  setExitModeHandler: (handler: ((nextMode: ViewerMode) => void) | null) => void;
}
declare function usePresentationSetup(input: UsePresentationSetupInput): PresentationSetupResult;
interface UseIOHandlersInput {
  state: ViewerState;
  slides: PptxSlide[];
  activeSlideIndex: number;
  canvasSize: CanvasSize;
  filePath: string | undefined;
  /** Host `storage` prop, forwarded to the Save / Save As handlers. */
  storage?: DocumentStorage | undefined;
  /** Reports a failed Save / Save As to the host and the user. */
  onSaveError?: ((error: unknown) => void) | undefined;
  history: EditorHistoryResult;
  ops: ElementOperations;
  zoom: {
    canvasStageRef: React$1.RefObject<HTMLDivElement | null>;
  };
  handlerRef: React$1.RefObject<PptxHandler | null>;
  /**
   * The one user-facing serialiser (`useSerialize`). Save As passes it the
   * output format, so the downloaded file carries every save option Save does.
   */
  serializeSlides: SerializeSlides;
  setContent: React$1.Dispatch<React$1.SetStateAction<ArrayBuffer | Uint8Array | null>>;
  /** The host's `onPropertiesChange` (document-properties edits). */
  onPropertiesChange?: ((updates: Partial<PptxCoreProperties>) => void) | undefined;
  /** The host's `onNotesUpdate` (speaker-notes edits). */
  onNotesUpdate?: ((notes: string) => void) | undefined;
  /** The resolved external-content switch, for decks opened for Compare. */
  allowExternalImages?: boolean;
  /** File > Options > Advanced > "Image Size and Quality" raster-scale multiplier. */
  imageExportScale?: number;
  /**
   * The raw `resolveImageResolutionScale(viewerOptions)` multiplier, fed into
   * GIF/video export's shared `resolveExportCaptureDecision`. See the
   * matching field on `UseExportHandlersInput`.
   */
  imageResolutionScale?: number;
  /** File > Options > Advanced > Save as PDF (vector pages or pictures, hidden slides). */
  pdfExportSettings?: PdfExportSettings;
  /** See the matching fields on `UseExportHandlersInput`. */
  pdfExportContainerRef?: UseExportHandlersInput['pdfExportContainerRef'];
  notifyPdfExport?: UseExportHandlersInput['notifyPdfExport'];
  dismissPdfExportNotice?: UseExportHandlersInput['dismissPdfExportNotice'];
  onPdfExportReport?: UseExportHandlersInput['onPdfExportReport'];
  hostFonts?: UseExportHandlersInput['hostFonts'];
}
interface IOHandlersResult {
  exportHandlers: ExportHandlersResult;
  printHandlers: PrintHandlersResult;
  themeHandlers: ThemeHandlersResult;
  propertyHandlers: PropertyHandlersResult;
}
declare function useIOHandlers(input: UseIOHandlersInput): IOHandlersResult;
interface UseContentLifecycleInput {
  content: ArrayBuffer | Uint8Array | null;
  filePath: string | undefined;
  /**
   * Whether autosave actually runs: the resolved `active` from the shared
   * `resolveAutosaveActivation` (host `autosave` prop as a ceiling, title-bar
   * toggle as the preference inside it), not the raw toggle.
   */
  autosaveEnabled?: boolean;
  /**
   * The resolved cadence in milliseconds, from the shared
   * `resolveAutosaveIntervalMs` (host `autosaveIntervalMs` prop > File >
   * Options > Save AutoRecover cadence > 120s default).
   */
  autosaveIntervalMs?: number;
  /** Host `storage` prop: recovery snapshots go to its recovery methods when it has them. */
  storage?: DocumentStorage;
  /** The host's `onAutosave`: called with the bytes of each recovery snapshot written. */
  onAutosave?: ((data: Uint8Array) => void) | undefined;
  /**
   * File > Fonts > "Embed fonts in the file". Forwarded to `useSerialize`, so
   * turning it off actually strips the embedded font data on the next save.
   */
  embedFonts?: boolean;
  slides: PptxSlide[];
  state: ViewerState;
  history: EditorHistoryResult;
  ops: ElementOperations;
  actionSoundHandlerRef: React$1.MutableRefObject<PptxHandler | null>;
  setIsEncryptedDialogOpen: React$1.Dispatch<React$1.SetStateAction<boolean>>;
  password?: string;
  transformCommittedText?: (text: string, previous?: string) => string;
  /** Forwarded to {@link useLoadContent}: fires after a parse applies. */
  onContentApplied?: () => void;
  /** Forwarded to {@link useLoadContent}: File > Options > Trust Center > "Allow external content". */
  allowExternalImages?: boolean;
  /** Forwarded to {@link useLoadContent}: the host `initialSlide` prop. */
  initialSlide?: number;
  /** Forwarded to {@link useFontInjection}: the host `googleFonts` prop. */
  googleFonts?: GoogleFontsOption;
  /** Forwarded to {@link useLoadContent}: the host `limits` prop. */
  limits?: PptxLoadLimits;
  /** Forwarded to {@link useLoadContent}: the viewer's host fonts (`useHostFonts`). */
  hostFonts?: UseLoadContentInput['hostFonts'];
  /** Forwarded to {@link useLoadContent}: see `useReadOnlyRecommendationState`. */
  setReadOnlyRecommendation: React$1.Dispatch<React$1.SetStateAction<ReadOnlyRecommendation>>;
  /** Forwarded to {@link useLoadContent}: see `useReadOnlyRecommendationState`. */
  setModifyVerifier: React$1.Dispatch<React$1.SetStateAction<PptxModifyVerifier | undefined>>;
  /** Forwarded to {@link useLoadContent}: see `useCompatibilityToastsState`. */
  setCompatToasts: React$1.Dispatch<React$1.SetStateAction<CompatibilityWarningToast[]>>;
}
interface ContentLifecycleResult {
  handlerRef: React$1.RefObject<PptxHandler | null>;
  /**
   * Serialise for the user: honours "Encrypt with Password". Takes the
   * optional output container (`ppsx`/`pptm`/...) so Save As shares it.
   */
  serializeSlides: SerializeSlides;
  /** The values a save is built from, read fresh (see `savedPresentationRevision`). */
  getChangeSources: () => readonly unknown[];
  /**
   * Serialise for bytes the viewer reads back itself (autosave snapshot,
   * re-serialise-then-reload). Always plaintext, so recovery - which has no
   * password to offer - can actually open them.
   */
  serializeForRecovery: () => Promise<Uint8Array | null>;
  autosaveStatus: AutosaveStatus;
}
declare function useContentLifecycle(input: UseContentLifecycleInput): ContentLifecycleResult;
interface UseKeyboardShortcutWiringInput {
  state: ViewerState;
  mode: ViewerMode;
  canEdit: boolean;
  slides: PptxSlide[];
  activeSlide: PptxSlide | undefined;
  ops: ElementOperations;
  manipulation: ElementManipulationHandlers;
  history: EditorHistoryResult;
  /**
   * F5 "From Beginning": the exact callback the Slide Show ribbon's "From
   * Beginning" button invokes (`presentation.enterPresentModeFromBeginning`),
   * so custom shows and the first-slide-of-the-show seeding behave identically
   * whether started from the button or the key.
   */
  onEnterPresentModeFromBeginning: () => void;
  /**
   * Shift+F5 "From Current Slide": the exact callback the ribbon's "From
   * Current Slide" button invokes, `onSetMode('present')` (which is
   * `handleSetMode`, so the audience-mirror guard and annotation prompt still
   * apply the same way they do for the button).
   */
  onSetMode: (mode: ViewerMode) => void;
  /** Ctrl/Cmd+M: the same entry point the ribbon's "New Slide" button uses. */
  handleAddSlide: () => void;
  /** Ctrl/Cmd+K: open the hyperlink dialog for the current selection. */
  onOpenHyperlinkDialog: () => void;
  /** Ctrl/Cmd+Shift+C: capture the current selection's format for the format painter. */
  copyFormatFromSelection: () => void;
  /** Ctrl/Cmd+Shift+V: apply the copied format to the given element ids. */
  pasteFormatToSelection: (targetIds: string[]) => void;
  /** Ctrl/Cmd+Alt+V: open the Paste Special dialog. */
  onPasteSpecial: () => void;
  /** Host UI customisation forwarded to `useKeyboardShortcuts`. */
  customization?: ResolvedCustomization;
}
declare function useKeyboardShortcutWiring(input: UseKeyboardShortcutWiringInput): void;
interface UseViewerIntegrationInput {
  transformCommittedText?: (text: string, previous?: string) => string;
  state: ViewerState;
  zoom: UseZoomViewportResult;
  history: EditorHistoryResult;
  presentation: PresentationSetupResult['presentation'];
  annotations: PresentationSetupResult['annotations'];
  actionSoundHandlerRef: PresentationSetupResult['actionSoundHandlerRef'];
  editorOps: EditorOperationsResult;
  dialogs: ViewerDialogsResult;
  gridSpacingPx: number;
  content: ArrayBuffer | Uint8Array | null;
  filePath: string | undefined;
  fileName?: string;
  /**
   * Whether autosave actually runs: the shared `resolveAutosaveActivation`
   * verdict (host `autosave` prop as a ceiling, title-bar toggle inside it).
   */
  autosaveEnabled: boolean;
  /** Host `storage` prop: Save goes to it, and so do recovery snapshots when it keeps them. */
  storage?: DocumentStorage;
  /** A Save / Save As failed: report it to the host and the user. */
  onSaveError?: (error: unknown) => void;
  /**
   * Whether the host permits autosave at all. Only the recovery prompt needs
   * this separately from `autosaveEnabled`: a user who merely switched the
   * toggle off should still be offered a snapshot from before the crash.
   */
  autosaveAllowed?: boolean;
  /**
   * The resolved cadence in milliseconds (shared `resolveAutosaveIntervalMs`).
   * Optional: omitting it keeps the shared 120s AutoRecover default.
   */
  autosaveIntervalMs?: number;
  /** File > Options > Trust Center > "Allow external content"; forwarded to `useContentLifecycle`. */
  allowExternalImages?: boolean;
  /** Host `initialSlide` prop: the slide shown after each load; forwarded to `useContentLifecycle`. */
  initialSlide?: number;
  /** Host `googleFonts` prop: the Google Fonts fallback policy; forwarded to `useFontInjection`. */
  googleFonts?: GoogleFontsOption;
  /** Host `limits` prop: the load limits; forwarded to `useContentLifecycle`. */
  limits?: PptxLoadLimits;
  /**
   * Host `fonts` prop: font files registered (`useHostFonts`) before the deck load starts; the
   * load waits for them and the vector PDF embeds them.
   */
  fonts?: HostFontsOption;
  /** Forwarded to `useContentLifecycle` -> `useLoadContent`: see `useReadOnlyRecommendationState`. */
  setReadOnlyRecommendation: Dispatch<SetStateAction<ReadOnlyRecommendation>>;
  /** Forwarded to `useContentLifecycle` -> `useLoadContent`: see `useReadOnlyRecommendationState`. */
  setModifyVerifier: Dispatch<SetStateAction<PptxModifyVerifier | undefined>>;
  /** Forwarded to `useContentLifecycle` -> `useLoadContent`: see `useCompatibilityToastsState`. */
  setCompatToasts: Dispatch<SetStateAction<CompatibilityWarningToast[]>>;
  canEdit: boolean;
  /**
   * Drop the crash-recovery copy once the host acknowledged the current revision (honours
   * Options > Save > "keep the last AutoRecover version"). Default: keep it.
   */
  discardRecoveryOnHostSave?: () => void;
  /** Additional insertion gate for a headless host's loaded read-only recommendation. */
  canInsertElement?: boolean;
  /**
   * Options > Advanced > "Prompt to keep ink annotations when exiting"
   * (default true). When false, exiting a slide show with annotations
   * skips the dialog and keeps them silently.
   */
  promptKeepInkAnnotations?: boolean;
  /**
   * File > Options > Advanced > "Image Size and Quality", resolved via the
   * shared `resolveImageResolutionScale`. Threaded into PNG/PDF export and
   * copy-slide-as-image so the option actually controls output resolution.
   */
  imageExportScale?: number;
  /**
   * The raw `resolveImageResolutionScale(viewerOptions)` multiplier, fed into
   * GIF/video export's shared `resolveExportCaptureDecision`. See the
   * matching field on `UseExportHandlersInput`.
   */
  imageResolutionScale?: number;
  /** File > Options > Advanced > Save as PDF (vector pages or pictures, hidden slides). */
  pdfExportSettings?: PdfExportSettings;
  /** The host's `onPdfExportReport`: what a vector PDF export approximated. */
  onPdfExportReport?: ((result: VectorPdfExportResult) => void) | undefined;
  mode: ViewerState['mode'];
  slides: PptxSlide[];
  activeSlide: PptxSlide | undefined;
  activeSlideIndex: number;
  canvasSize: ViewerState['canvasSize'];
  loading: boolean;
  error: string | null;
  ref: ForwardedRef<PowerPointViewerHandle>;
  setContent: Dispatch<SetStateAction<ArrayBuffer | Uint8Array | null>>;
  onContentChange: ((content: Uint8Array) => void) | undefined;
  onDirtyChange: ((dirty: boolean) => void) | undefined;
  onActiveSlideChange: ((index: number) => void) | undefined;
  onModeChange: ((mode: ViewerMode) => void) | undefined;
  onZoomChange: ((zoom: number) => void) | undefined;
  onSelectionChange: ((ids: string[]) => void) | undefined;
  onSlideCountChange: ((count: number) => void) | undefined;
  /** The host's `onAutosave`: bytes of each recovery snapshot written. */
  onAutosave?: ((content: Uint8Array) => void) | undefined;
  /** The host's `onAutosaveStatus`: every autosave lifecycle transition. */
  onAutosaveStatus?: ((status: ViewerAutosaveStatus) => void) | undefined;
  /** The host's `onAutosaveRecovery`: a recovery snapshot was offered. */
  onAutosaveRecovery?: ((record: AutosaveRecord) => void) | undefined;
  /** The host's `onPropertiesChange`: a document-properties edit. */
  onPropertiesChange?: ((updates: Partial<PptxCoreProperties>) => void) | undefined;
  /** The host's `onNotesUpdate`: a speaker-notes edit. */
  onNotesUpdate?: ((notes: string) => void) | undefined;
  /** The host's `onPresentationChange`: slide show mode entered or left. */
  onPresentationChange?: ((presenting: boolean) => void) | undefined;
  /** Host UI customisation helpers, spread onto the imperative handle. */
  customizationApi?: ViewerCustomizationApi;
  /** Resolved host UI customisation, read by the keyboard shortcuts. */
  customization?: ResolvedCustomization;
}
interface ViewerIntegrationResult {
  exportHandlers: IOHandlersResult['exportHandlers'];
  printHandlers: IOHandlersResult['printHandlers'];
  themeHandlers: IOHandlersResult['themeHandlers'];
  propertyHandlers: IOHandlersResult['propertyHandlers'];
  showKeepAnnotationsDialog: AnnotationHandlersResult['showKeepAnnotationsDialog'];
  handleSetMode: AnnotationHandlersResult['handleSetMode'];
  handleKeepAnnotations: AnnotationHandlersResult['handleKeepAnnotations'];
  handleDiscardAnnotations: AnnotationHandlersResult['handleDiscardAnnotations'];
  handleEnterPresenterView: AnnotationHandlersResult['handleEnterPresenterView'];
  handleEnterRehearsalMode: AnnotationHandlersResult['handleEnterRehearsalMode'];
  autosaveStatus: AutosaveStatus;
  /** The values a save is built from, read fresh (File > Save compares them before and after). */
  getChangeSources: () => readonly unknown[];
  /** The crash-recovery prompt (shared descriptor) plus its accept/decline actions. */
  recovery: UseRecoveryDetectionResult;
  isEncryptedDialogOpen: boolean;
  setIsEncryptedDialogOpen: Dispatch<SetStateAction<boolean>>;
  /** Stable `PowerPointViewerAPI` view of the live handle (region `context.viewer`). */
  viewerApi: PowerPointViewerAPI;
  /** The loaded core handler, exposed for the AI bridge (`getHandler`). */
  handlerRef: RefObject<PptxHandler | null>;
  /** Families the host `fonts` registered and loaded, for the ribbon's font pickers. */
  hostFontFamilies: readonly string[];
  /**
   * Bumped each time the load pipeline finishes applying parsed content to
   * viewer state. Collaboration watches it to re-adopt the shared doc's
   * slides when a local load lands mid-session (see useYjsDocumentSync).
   */
  loadVersion: number;
}
declare function useViewerIntegration(input: UseViewerIntegrationInput): ViewerIntegrationResult;
interface UseReducedMotionResult {
  /** Whether the OS reports prefers-reduced-motion: reduce. */
  osReducedMotion: boolean;
  /** Whether the user has manually toggled reduced motion on. */
  manualReducedMotion: boolean;
  /** Effective value: true when either OS or manual toggle is active. */
  reducedMotion: boolean;
  /** Toggle the manual override on/off. */
  toggleReducedMotion: () => void;
  /** Set the manual override to a specific value. */
  setManualReducedMotion: (value: boolean) => void;
}
/**
 * Detects the OS `prefers-reduced-motion` media query and provides a
 * manual toggle for users who want to disable animations in the viewer
 * without changing their OS settings.
 *
 * @returns {@link UseReducedMotionResult}
 */
declare function useReducedMotion(): UseReducedMotionResult;
interface UseViewerOptionsResult {
  /** Imperative store: `setValue`, `setRibbonTabHidden`, `reset`, ... */
  optionsStore: ViewerOptionsStore;
  /** Reactive snapshot; a new object per change, stable between changes. */
  options: ViewerOptions;
}
/**
 * Owns the File > Options store for a viewer instance. The store hydrates
 * from (and persists to) the shared `pptx-viewer-prefs` localStorage entry,
 * so choices survive reloads without any host wiring.
 */
declare function useViewerOptions(): UseViewerOptionsResult;
interface ToolbarVisibility {
  /** True when `id` is present in the host's `hiddenActions` list. */
  isHidden: (id: ToolbarActionId) => boolean;
  /**
   * True when a ribbon-section id should render: neither the host's
   * `hiddenActions` list nor the user's own Options > Customize Ribbon
   * unticked it. React's local `ToolbarSection` union has two contextual
   * ids (`text`, `arrange`) that are not part of the shared `ToolbarTabId`
   * catalogue; those always render since hiding them is outside this
   * feature's scope.
   */
  isTabVisible: (id: string) => boolean;
}
/**
 * Pure derivation, extracted from the hook so it can be unit-tested without
 * a React renderer (matches the convention used by the other small
 * derivation hooks in this directory).
 *
 * `hiddenTabIds` is the user's own Options > Customize Ribbon selection
 * (`options.ribbon.hiddenTabIds`); the File tab can never be hidden by it,
 * matching the shared `resolveVisibleRibbonTabs`.
 */
declare function computeToolbarVisibility(hiddenActions: readonly ToolbarActionId[] | undefined, hiddenTabIds?: readonly ToolbarTabId[]): ToolbarVisibility;
/**
 * Builds a stable `{ isHidden, isTabVisible }` pair from the host-supplied
 * `hiddenActions` list and the live Options > Customize Ribbon selection
 * (read from `ViewerOptionsContext`, so this reacts to a mid-session change
 * without every caller having to thread the options snapshot through).
 * Recomputed only when the list reference or the hidden-tab set changes.
 */
declare function useToolbarVisibility(hiddenActions: readonly ToolbarActionId[] | undefined): ToolbarVisibility;
/**
 * Input for {@link useLayoutSwitching}.
 */
interface UseLayoutSwitchingInput {
  /** Current PPTX handler instance (may be null before load). */
  handler: PptxHandler | null;
  /** Current slides array. */
  slides: PptxSlide[];
  /** Index of the currently active slide. */
  activeSlideIndex: number;
  /** Element operations for updating the slides array. */
  ops: ElementOperations;
  /** Editor history for marking dirty state. */
  history: EditorHistoryResult;
  /**
   * Called with the slide's refreshed layout / master artwork after a switch.
   *
   * The viewer keeps that artwork outside `slide.elements`, so nothing else
   * would notice the relationship change and the canvas would keep painting the
   * previous layout until the file was reopened.
   */
  onTemplateElementsChanged?: (slideId: string, elements: PptxElement[]) => void;
}
/**
 * Result returned by {@link useLayoutSwitching}.
 */
interface LayoutSwitchingResult {
  /** Available layouts for the active slide (populated after calling `loadAvailableLayouts`). */
  availableLayouts: PptxLayoutOption[];
  /** Whether a layout operation is in progress. */
  isLoading: boolean;
  /** Load the available layouts for the current slide. */
  loadAvailableLayouts: () => Promise<void>;
  /** Apply a layout to the active slide by its archive path. */
  applyLayout: (layoutPath: string) => Promise<void>;
  /**
   * Build the artwork thumbnails the New Slide / Layout galleries draw.
   *
   * Deliberately a callback rather than state: parsing every layout is only
   * worth doing once the user opens one of those menus, and core memoises the
   * result so reopening costs nothing.
   */
  loadLayoutPreviews: () => Promise<PptxLayoutPreview[]>;
  /** The current slide's layout path (if known). */
  currentLayoutPath: string | undefined;
}
/**
 * Hook that provides layout switching capabilities for the editor.
 *
 * @example
 * ```tsx
 * const { availableLayouts, applyLayout, loadAvailableLayouts } =
 *   useLayoutSwitching({ handler, slides, activeSlideIndex, ops, history });
 *
 * // Load layouts when the user opens a layout picker
 * await loadAvailableLayouts();
 *
 * // Switch to a different layout
 * await applyLayout("ppt/slideLayouts/slideLayout3.xml");
 * ```
 */
declare function useLayoutSwitching(input: UseLayoutSwitchingInput): LayoutSwitchingResult;
interface VirtualizedSlidesOptions {
  /** Total number of slide items. */
  totalItems: number;
  /** Estimated height of each slide item in pixels. */
  itemHeight: number;
  /** Number of extra items to render above/below the viewport. */
  overscan?: number;
}
interface VirtualizedSlidesResult extends VirtualizedRange {
  /** Callback ref for the scroll container; re-wires scroll tracking whenever it mounts. */
  scrollContainerRef: (el: HTMLDivElement | null) => void;
  /** Call this to scroll a specific index into view. */
  scrollToIndex: (index: number, behavior?: ScrollBehavior) => void;
  /**
   * Report the keys of the rows now rendered. A row new to the window is
   * listed in `readyRows` once scrolling pauses, so its thumbnail is built
   * then rather than during the scroll.
   */
  syncRows: (keys: readonly string[]) => void;
  /** Rendered rows whose deferred thumbnail may be built. */
  readyRows: ReadonlySet<string>;
}
declare function useVirtualizedSlides({ totalItems, itemHeight, overscan }: VirtualizedSlidesOptions): VirtualizedSlidesResult;
/**
 * Minimum touch target size (px) per WCAG accessibility guidelines. Re-exported
 * from `pptx-viewer-shared`'s `MIN_TOUCH_TARGET_PX` (the single source of truth
 * every binding's dense-panel controls size against) under this module's
 * existing name, for API stability.
 */
declare const MIN_TOUCH_TARGET = 44;
interface UseIsMobileResult {
  /** True when the browser viewport width is below 768px. */
  isMobile: boolean;
  /** True when the browser viewport width is 768..1023px. */
  isTablet: boolean;
  /** True when the browser viewport width is >= 1024px. */
  isDesktop: boolean;
  /** True on devices with touch capability. */
  isTouchDevice: boolean;
  /** Current device orientation (portrait or landscape). */
  orientation: DeviceOrientation;
  /** True when the virtual keyboard is likely visible (viewport height shrank significantly). */
  isVirtualKeyboardOpen: boolean;
  /** Raw browser viewport width (px), for decision functions that need more than a tier flag. */
  viewportWidth: number;
  /** Raw browser viewport height (px). */
  viewportHeight: number;
}
declare function useIsMobile(): UseIsMobileResult;
interface UseTouchGesturesInput {
  /** The element to attach touch listeners to. */
  targetRef: React.RefObject<HTMLElement | null>;
  /** Current zoom scale: used as the baseline for pinch gestures. */
  currentScale: number;
  /** Callbacks for gesture events. */
  callbacks: TouchGestureCallbacks;
  /** Set to false to disable all gesture handling. Default: true. */
  enabled?: boolean;
}
declare function useTouchGestures(input: UseTouchGesturesInput): void;
interface UseKeyboardInsetsResult {
  /** CSS pixels the on-screen keyboard currently covers (0 when closed). */
  keyboardInset: number;
  /** True when the inset is large enough to count as an open keyboard. */
  isKeyboardOpen: boolean;
}
declare function useKeyboardInsets(enabled?: boolean): UseKeyboardInsetsResult;
interface ClipboardInput {
  activeSlide: PptxSlide | undefined;
  activeSlideIndex: number;
  selectedElement: PptxElement | null;
  effectiveSelectedIds: string[];
  editTemplateMode: boolean;
  clipboardPayload: {
    element: PptxElement;
    isTemplate: boolean;
  } | null;
  setClipboardPayload: React.Dispatch<React.SetStateAction<{
    element: PptxElement;
    isTemplate: boolean;
  } | null>>;
  ops: ElementOperations;
  history: EditorHistoryResult;
  /** Notified with the freshly-inserted clone after an ordinary paste. */
  onPasted?: (element: PptxElement) => void;
}
declare function useClipboardHandlers(input: ClipboardInput): ClipboardHandlers;
interface UseDerivedElementStateInput {
  slides: PptxSlide[];
  activeSlideIndex: number;
  templateElementsBySlideId: Record<string, PptxElement[]>;
  selectedElementId: string | null;
  selectedElementIds: string[];
  slideMasters: PptxSlideMaster[];
  activeMasterIndex: number;
  activeLayoutIndex: number | null;
  notesMaster: PptxNotesMaster | undefined;
  handoutMaster: PptxHandoutMaster | undefined;
}
interface DerivedElementState {
  activeSlide: PptxSlide | undefined;
  templateElements: PptxElement[];
  elementLookup: Map<string, PptxElement>;
  selectedElement: PptxElement | null;
  effectiveSelectedIds: string[];
  selectedElementIdSet: Set<string>;
  selectedElements: PptxElement[];
  activeMaster: PptxSlideMaster | undefined;
  activeLayout: PptxSlideLayout | undefined;
  masterViewElements: PptxElement[];
  notesMasterElements: PptxElement[];
  handoutMasterElements: PptxElement[];
}
declare function useDerivedElementState(input: UseDerivedElementStateInput): DerivedElementState;
interface UseDialogCustomShowsInput {
  activeSlide: PptxSlide | undefined;
  customShows: Array<{
    id: string;
    name: string;
    slideRIds: string[];
  }>;
  activeCustomShowId: string | null;
  setCustomShows: React.Dispatch<React.SetStateAction<Array<{
    id: string;
    name: string;
    slideRIds: string[];
  }>>>;
  setActiveCustomShowId: React.Dispatch<React.SetStateAction<string | null>>;
  history: EditorHistoryResult;
  /** Replaces the deck's slides (used when removing a show clears jumps into it). */
  setSlides?: React.Dispatch<React.SetStateAction<PptxSlide[]>>;
}
interface UseDialogCustomShowsResult {
  /** OK in the Custom Shows dialog: store the shows, clear jumps into removed ones. */
  handleCommitCustomShows: (shows: PptxCustomShow[], clearedSlides: PptxSlide[] | undefined) => void;
  handleCreateCustomShow: () => void;
  handleRenameActiveCustomShow: () => void;
  handleDeleteActiveCustomShow: () => void;
  handleToggleCurrentSlideInActiveShow: () => void;
  isCurrentSlideInActiveShow: boolean;
}
declare function useDialogCustomShows(input: UseDialogCustomShowsInput): UseDialogCustomShowsResult;
/**
 * useExportSaveAs: Save-As format handlers and the deck-JSON export.
 *
 * Save As is `useSerialize` with an output format. It used to assemble a
 * SECOND save-options object of its own, and every option added to
 * `useSerialize` afterwards (`viewProperties`, the table-style map and its
 * default id / deletions, `embedFonts`) was missing from it: a table style
 * edited in the inspector reached `getContent()` and autosave, but the file
 * the backstage Save button downloaded came back with `ppt/tableStyles.xml`
 * byte-identical to the original. The other four bindings route the format
 * through their main builder; React now does too.
 */
interface UseExportSaveAsInput {
  slides: PptxSlide[];
  /** Separated master/layout (template) elements, merged back at save time. */
  templateElementsBySlideId: Record<string, PptxElement[]>;
  filePath: string | undefined;
  /** Host `storage` prop: when set, the saved bytes go to `storage.save()`, not a download. */
  storage?: DocumentStorage | undefined;
  /** Reports a failed Save / Save As (serialising, or the host's storage rejected). */
  onSaveError?: ((error: unknown) => void) | undefined;
  /** `useSerialize`'s callback: the one place save options are assembled. */
  serializeSlides: SerializeSlides;
  /** Presentation-level state, carried into the deck-JSON export document. */
  headerFooter: PptxHeaderFooter;
  presentationProperties: PptxPresentationProperties;
  customShows: Array<{
    id: string;
    name: string;
    slideRIds: string[];
  }>;
  sections: PptxSection[];
  coreProperties: PptxCoreProperties | undefined;
  appProperties: PptxAppProperties | undefined;
  customProperties: PptxCustomProperty[];
  tagCollections: PptxTagCollection[];
  notesMaster: PptxNotesMaster | undefined;
  handoutMaster: PptxHandoutMaster | undefined;
  /** Live theme, carried into the deck-JSON export document. */
  theme: PptxTheme | undefined;
  /** Slide canvas size in CSS pixels, carried into the deck-JSON export. */
  canvasSize: CanvasSize;
  /** The EMU `p:sldSz` the viewer holds; see `UseExportHandlersInput`. */
  slideSizeEmu?: SlideSizeEmu | undefined;
}
interface ExportSaveAsResult {
  handleExportJson: () => void;
  /** Resolves false when nothing was saved (no deck yet, or the save or the host's storage failed). */
  handleSaveAsFormat: (format: PptxSaveFormat, reason?: DocumentSaveReason) => Promise<boolean | void>;
  /** File > Save: `.pptx`, reported to host storage as `save`. */
  handleSave: () => void;
  handleSaveAsPptx: () => void;
  handleSaveAsPpsx: () => void;
  handleSaveAsPptm: () => void;
  handleSaveAsPpt: () => void;
}
declare function useExportSaveAs(input: UseExportSaveAsInput): ExportSaveAsResult;
interface UseFontInjectionInput {
  embeddedFonts: PptxEmbeddedFont[];
  slides: PptxSlide[];
  /** Host `googleFonts` policy: unset loads from Google, `false` disables, `{ baseUrl }` mirrors. */
  googleFonts?: GoogleFontsOption;
}
declare function useFontInjection({ embeddedFonts, slides, googleFonts }: UseFontInjectionInput): void;
interface GroupAlignLayerInput {
  activeSlide: PptxSlide | undefined;
  activeSlideIndex: number;
  selectedElement: PptxElement | null;
  effectiveSelectedIds: string[];
  selectedElements: PptxElement[];
  elementLookup: Map<string, PptxElement>;
  /** Slide bounds in px; a lone element aligns against these (Align to Slide). */
  canvasSize?: {
    width: number;
    height: number;
  };
  editTemplateMode?: boolean;
  setSelectedElementIds: React.Dispatch<React.SetStateAction<string[]>>;
  ops: ElementOperations;
  history: EditorHistoryResult;
}
declare function useGroupAlignLayerHandlers(input: GroupAlignLayerInput): GroupAlignLayerHandlers;
interface UseKeyboardShortcutsInput {
  /** Container element ref, kept for API compatibility with the shell. */
  containerRef: React.RefObject<HTMLDivElement | null>;
  mode: ViewerMode;
  canEdit: boolean;
  /** Omitted preserves custom callers; false leaves native paste unclaimed. */
  canPaste?: boolean;
  /** Whether any element is currently being inline-edited (text box). */
  inlineEditingElementId: string | null;
  /** Whether a table cell is being edited. */
  tableEditorState: TableCellEditorState | null;
  /** Current drawing tool: shortcuts are suppressed when drawing. */
  activeTool: DrawingTool;
  /** Whether at least one element is selected. */
  hasSelection: boolean;
  /**
   * Host UI customisation: disabled / remapped editor shortcuts, and the
   * `presentMode` feature gate for F5 / Shift+F5. Omitted customises nothing.
   */
  customization?: ResolvedCustomization;
  /** The IDs of the currently selected elements (effective). */
  effectiveSelectedIds: string[];
  onDelete: () => void;
  onCopy: () => void;
  onCut: () => void;
  onPaste: () => void;
  onDuplicate: () => void;
  onUndo: () => void;
  onRedo: () => void;
  onSelectAll: () => void;
  onEscape: () => void;
  /** Move selected elements by (dx, dy). */
  onNudge: (dx: number, dy: number) => void;
  /** Group the selection into one group element (Ctrl/Cmd+G). */
  onGroup?: () => void;
  /** Ungroup the selected group (Ctrl/Cmd+Shift+G). */
  onUngroup?: () => void;
  /** Show or hide the keyboard-shortcut reference ("?"). */
  onToggleShortcuts?: () => void;
  /**
   * Open or close the find bar (Ctrl/Cmd+F). Left unwired by the default
   * shell, where `useFindReplace` owns the find state and resolves the same
   * chord against the same shared keymap; the case exists so the switch stays
   * exhaustive and so a host driving this hook directly can handle it.
   */
  onFind?: () => void;
  /** Navigate to previous visible slide (edit mode, no selection). */
  onPrevSlide?: () => void;
  /** Navigate to next visible slide (edit mode, no selection). */
  onNextSlide?: () => void;
  /** `F5`: start the show on its first slide. Same entry point as the Slide Show ribbon's "From Beginning". */
  onStartShowFromBeginning: () => void;
  /** `Shift+F5`: start the show on the current slide. Same entry point as the ribbon's "From Current Slide". */
  onStartShowFromCurrent: () => void;
  /** Ctrl/Cmd+L: set paragraph alignment to left. */
  onAlignLeft?: () => void;
  /** Ctrl/Cmd+E: set paragraph alignment to center. */
  onAlignCenter?: () => void;
  /** Ctrl/Cmd+R: set paragraph alignment to right. */
  onAlignRight?: () => void;
  /** Ctrl/Cmd+J: set paragraph alignment to justify. */
  onAlignJustify?: () => void;
  /** Ctrl/Cmd+Shift+> or Ctrl/Cmd+]: step the selection's font size up PowerPoint's size ladder. */
  onIncreaseFontSize?: () => void;
  /** Ctrl/Cmd+Shift+< or Ctrl/Cmd+[: step the selection's font size down PowerPoint's size ladder. */
  onDecreaseFontSize?: () => void;
  /** Ctrl/Cmd+Shift+C: copy the selection's formatting (format painter). */
  onCopyFormat?: () => void;
  /** Ctrl/Cmd+Shift+V: apply the copied formatting to the selection. */
  onPasteFormat?: () => void;
  /** Ctrl/Cmd+M: insert a new slide. */
  onNewSlide?: () => void;
  /** Ctrl/Cmd+K: open the hyperlink dialog. */
  onHyperlink?: () => void;
  /** Ctrl/Cmd+H: open Find and Replace. */
  onFindReplace?: () => void;
  /** Ctrl/Cmd+Space: clear character formatting on the selection. */
  onClearFormatting?: () => void;
  /** Tab: select the next element on the slide. */
  onCycleSelectionNext?: () => void;
  /** Shift+Tab: select the previous element on the slide. */
  onCycleSelectionPrev?: () => void;
  /** Enter inside the slide: edit the selected element's text. */
  onEditText?: () => void;
  /** Ctrl/Cmd+Alt+V: open the Paste Special dialog. */
  onPasteSpecial?: () => void;
}
declare function useKeyboardShortcuts(input: UseKeyboardShortcutsInput): void;
/** Input for the merge shapes handler. */
interface MergeShapesHandlerInput {
  activeSlide: PptxSlide | undefined;
  activeSlideIndex: number;
  /** The selection in SELECTION order: the first entry's formatting survives. */
  selectedElements: PptxElement[];
  effectiveSelectedIds: string[];
  setSelectedElementIds: React.Dispatch<React.SetStateAction<string[]>>;
  ops: ElementOperations;
  history: EditorHistoryResult;
}
/** Handlers returned by the merge shapes hook. */
interface MergeShapesHandlers {
  handleMergeShapes: (operation: MergeShapeOperation) => void;
  canMergeShapes: boolean;
}
declare function useMergeShapesHandler(input: MergeShapesHandlerInput): MergeShapesHandlers;
interface ResizablePanelSizes {
  leftWidth: number;
  rightWidth: number;
  bottomHeight: number;
}
interface UseResizablePanelsResult extends ResizablePanelSizes {
  onResizeLeft: (delta: number) => void;
  onResizeRight: (delta: number) => void;
  onResizeBottom: (delta: number) => void;
}
declare function useResizablePanels(): UseResizablePanelsResult;
interface UseSwipeNavigationInput {
  /** Whether swipe navigation is active. */
  enabled: boolean;
  /** Advance to the next slide (swipe left). */
  onNext: () => void;
  /** Go to the previous slide (swipe right). */
  onPrev: () => void;
}
interface UseSwipeNavigationResult {
  onTouchStart: (e: React$1.TouchEvent) => void;
  onTouchEnd: (e: React$1.TouchEvent) => void;
}
declare function useSwipeNavigation(input: UseSwipeNavigationInput): UseSwipeNavigationResult;
interface UseAnimationPlaybackInput {
  slides: PptxSlide[];
  onPlayActionSound?: (soundPath: string) => void;
  /** When false, all animations are skipped (elements shown immediately). */
  showWithAnimation?: boolean;
  /**
   * The slide canvas size (px), in the same unit the elements' own
   * `x`/`y`/`width`/`height` are authored in. Lets `PresentationAnimationController
   * .fromSlide` resolve a `p:anim` formula that needs the animated shape's real
   * box (e.g. Grow And Turn's `-#ppt_w/2` fly-in) instead of falling back.
   */
  canvasSize?: {
    width: number;
    height: number;
  };
  /** The deck's resolved theme colour map, for a scheme-colour (`a:schemeClr`) animation stop. */
  themeColorMap?: Readonly<Record<string, string>>;
  /**
   * `viewerOptions.advanced.pixelateMosaicAnimation`. `true` plays the
   * blocky mosaic reveal for `p:animEffect/@filter="pixelate"`; omitted or
   * `false` (the default, matching PowerPoint's own behaviour) snaps the
   * element to its end state. See `resolveFilterEffect`'s doc in
   * `pptx-viewer-shared`'s `animation-filter-effects.ts`.
   */
  pixelateMosaicAnimation?: boolean;
}
/** How a slide's animation timeline should be seeded when it becomes active. */
interface SeedSlideAnimationOptions {
  /**
   * Seed the slide as fully built instead of playing it from the start.
   *
   * PowerPoint shows a slide you step BACKWARD onto with its builds already
   * complete; a further back press then walks them off. Replaying from zero
   * made a deck whose opening build auto-starts restart every time the
   * presenter stepped back onto it.
   */
  completed?: boolean;
}
interface UseAnimationPlaybackResult {
  presentationAnimations: PresentationAnimationRuntime[];
  presentationElementStates: Map<string, ElementAnimationState>;
  presentationKeyframesCss: string;
  interactiveTriggerShapeIds: ReadonlySet<string>;
  hoverTriggerShapeIds: ReadonlySet<string>;
  clearPresentationTimers: () => void;
  playNextAnimationGroup: () => boolean;
  handleInteractiveShapeClick: (shapeId: string) => boolean;
  handleHoverStart: (shapeId: string) => boolean;
  handleHoverEnd: (shapeId: string) => void;
  runPresentationEntranceAnimations: (slideIndex: number, options?: SeedSlideAnimationOptions) => void;
  /**
   * Seed a slide's animation timeline WITHOUT starting playback: builds the
   * controller and applies the initial element states (entrance-animated
   * elements hidden). Must run synchronously with the slide swap so the new
   * slide's first paint never shows animated elements at their final state.
   */
  seedSlideAnimations: (slideIndex: number, options?: SeedSlideAnimationOptions) => void;
  /**
   * Start playback for a previously seeded slide: schedules the opening
   * auto-play group and the legacy entrance-animation timers. Called after the
   * slide's transition has finished (or immediately for instant transitions).
   */
  startSlideAnimations: (slideIndex: number) => void;
  /**
   * True while the active slide is showing its builds as already complete
   * because the presenter stepped backward onto it. The next backward press
   * replays the slide instead of leaving it (PowerPoint's behaviour).
   */
  isSeededCompleted: () => boolean;
  /** Exposed so the orchestrator can schedule additional timers (e.g. auto-advance). */
  presentationTimersRef: React.RefObject<number[]>;
}
declare function useAnimationPlayback(input: UseAnimationPlaybackInput): UseAnimationPlaybackResult;
interface UseRehearsalTimingsInput {
  containerRef: React.RefObject<HTMLElement | null>;
  onSetMode: (mode: ViewerMode) => void;
  onSaveRehearsalTimings?: (timings: Record<number, number>) => void;
  setPresentationStartTime: (time: number | null) => void;
  setPresenterMode: (mode: boolean) => void;
}
interface UseRehearsalTimingsResult {
  rehearsing: boolean;
  recordedTimings: Readonly<Record<number, number>>;
  showRehearsalSummary: boolean;
  rehearsalPaused: boolean;
  /** Time on the current slide, paused time excluded (the controller ticks it). */
  slideElapsedMs: number;
  /** Time since the rehearsal started, paused time excluded. */
  totalElapsedMs: number;
  /** The show moved to `slideIndex` (records the slide being left). */
  moveRehearsal: (slideIndex: number) => void;
  /** The show ended: record the current slide and open the summary. */
  finishRehearsal: () => void;
  /** A plain show is starting: drop any rehearsal. */
  cancelRehearsal: () => void;
  /** The show opened on `slideIndex`: start the clock if a rehearsal was requested. */
  beginPendingRehearsal: (slideIndex: number) => void;
  dismissRehearsalSummary: () => void;
  saveRehearsalTimings: () => void;
  enterRehearsalMode: () => void;
  toggleRehearsalPause: () => void;
}
declare function useRehearsalTimings(input: UseRehearsalTimingsInput): UseRehearsalTimingsResult;
interface UsePresentationKeyboardInput {
  mode: ViewerMode;
  movePresentationSlide: (direction: 1 | -1) => void;
  /** Jump to a 0-based slide index (Home / End / typed slide number). */
  navigateToSlide: (index: number) => void;
  /** Total slide count, bounding the typed "slide number + Enter" jump. */
  slideCount: number;
  /**
   * Deck indexes the show visits, in show order (hidden slides removed).
   * Home / End land on the show's first / last slide, so a deck whose first
   * or last slide is hidden does not open one on a key PowerPoint treats as
   * "go to the start / end of the show".
   */
  showSlideIndexes: number[];
  onSetMode: (mode: ViewerMode) => void;
  /** Select a pointer tool (Ctrl+L / Ctrl+P / Ctrl+A / Ctrl+E). */
  onSetPointerTool?: (tool: PresentationPointerTool | 'arrow') => void;
  /** Erase this slide's ink annotations (E). */
  onEraseAnnotations?: () => void;
  /** Show or hide ink markup (Ctrl+M). */
  onToggleInkMarkup?: () => void;
  /** Show or hide the slide-show chrome (Ctrl+H). */
  onToggleToolbar?: () => void;
  /** Open the All Slides navigator (Ctrl+S). */
  onShowAllSlides?: () => void;
  /** Show or hide live captions (J). */
  onToggleSubtitles?: () => void;
  /** Pause or resume the timed advance (S). */
  onToggleAutoAdvance?: () => void;
  onToggleBlackScreen?: () => void;
  onToggleWhiteScreen?: () => void;
  /** End a running rehearsal (records the current slide, opens the summary). */
  finishRehearsal: () => void;
}
/**
 * Registers PowerPoint's slide-show shortcuts while a show is running.
 *
 * The key-to-action mapping lives in `pptx-viewer-shared` so every binding
 * resolves the same chords; this hook only performs the resulting actions.
 */
declare function usePresentationKeyboard(input: UsePresentationKeyboardInput): void;
interface UseSlideNavigationInput {
  slides: PptxSlide[];
  visibleSlideIndexes: number[];
  presentationSlideIndex: number;
  setPresentationSlideIndex: (index: number) => void;
  setPresentationSlideVisible: (visible: boolean) => void;
  setTransitionOverlay: (state: PresentationTransitionOverlayState | null) => void;
  onSetMode: (mode: ViewerMode) => void;
  onSetActiveSlideIndex: (index: number) => void;
  onPlayActionSound?: (soundPath: string) => void;
  /** Stop the current transition sound (`p:sndAc/p:endSnd`). See `slide-transition.ts`. */
  onStopActionSound?: () => void;
  loopContinuously?: boolean;
  /** Whether to use rehearsed auto-advance timings. When false, slides advance only on click. */
  useTimings?: boolean;
  /**
   * Fired when the user advances past the last slide (no loop, no rehearsal).
   * The presentation-mode hook uses it for PowerPoint's "End with black
   * slide" behavior. When absent, advancing past the end clamps as before.
   */
  onAdvancePastLastSlide?: () => void;
  playNextAnimationGroup: () => boolean;
  clearPresentationTimers: () => void;
  /** Seed the incoming slide's initial animation states (no playback). */
  seedSlideAnimations: (slideIndex: number, options?: {
    completed?: boolean;
  }) => void;
  /** Start the seeded slide's playback (auto-play group + entrance timers). */
  startSlideAnimations: (slideIndex: number) => void;
  presentationTimersRef: {
    current: number[];
  };
  /** The show's one timed tick (see `useShowAutoAdvance`). */
  autoAdvanceTimer: ShowAutoAdvanceTimer;
  rehearsing: boolean;
  /** End a running rehearsal (records the current slide, opens the summary). */
  finishRehearsal: () => void;
  /** `ppaction://hlinkshowjump?jump=lastslideviewed`. */
  onLastViewed?: () => void;
  /** `ppaction://customshow?id=<id>[&return=true]`. */
  onCustomShow?: (customShowId: string, returnAfter: boolean) => void;
  /** `ppaction://hlinkfile`. */
  onOpenFile?: (target: string) => void;
  /** `ppaction://hlinkpres`. */
  onOpenPresentation?: (target: string) => void;
  /** `ppaction://media`. */
  onPlayMedia?: (elementId: string | undefined) => void;
  /** `ppaction://ole?verb=<n>`. */
  onOleVerb?: (verb: number, elementId: string | undefined) => void;
  /** `ppaction://program`. */
  onRunProgram?: (target: string) => void;
  /**
   * A pending "return to zoom" excursion armed by `useZoomNavigation`'s
   * `handleZoomClick`. Consulted on every forward advance: once the show
   * reaches `excursion.endSlideIndex`, the step jumps back to
   * `excursion.returnSlideIndex` (playing the zoom's own `transitionDur`)
   * instead of continuing linearly through the deck.
   */
  zoomExcursionRef: React.RefObject<ZoomExcursion | undefined>;
}
interface UseSlideNavigationResult {
  movePresentationSlide: (direction: 1 | -1, trigger?: SlideAdvanceTrigger) => void;
  navigateToSlide: (slideIndex: number, transitionOverride?: PptxSlideTransition) => void;
  /** `elementId` is the clicked element, for the verbs that act on it (`playMedia`, `oleVerb`). */
  handlePresentationAction: (action: PptxAction, elementId?: string) => void;
  scheduleAutoAdvanceForSlide: (slideIndex: number) => void;
}
declare function useSlideNavigation(input: UseSlideNavigationInput): UseSlideNavigationResult;
/**
 * Input for the useZoomNavigation sub-hook.
 */
interface UseZoomNavigationInput {
  slides: readonly PptxSlide[];
  /** Navigate to a specific slide index, optionally overriding the destination's own transition. */
  navigateToSlide: (slideIndex: number, transitionOverride?: PptxSlideTransition) => void;
  /**
   * Shared with `useSlideNavigation`'s forward-advance step: set here on a
   * zoom click that requests `returnToParent`, and consumed there once the
   * show reaches the end of the zoom's target range.
   */
  zoomExcursionRef: React.RefObject<ZoomExcursion | undefined>;
}
/**
 * Return type for the useZoomNavigation sub-hook.
 */
interface UseZoomNavigationResult {
  /**
   * Handle a zoom element (or Summary Zoom tile) click: navigates to the
   * target slide, applying the zoom's own `transitionDur` when authored, and
   * (when the target's `returnToParent` is set) arms an excursion so the
   * next forward "advance" past the target's range returns here instead of
   * continuing linearly through the deck.
   */
  handleZoomClick: (target: ZoomNavigationTarget, returnSlideIndex: number) => void;
  /** Clear a pending zoom excursion (e.g. when presentation mode ends). */
  clearZoomReturn: () => void;
}
/**
 * Sub-hook that manages zoom element navigation in presentation mode.
 *
 * The actual "return to zoom" jump is executed by `useSlideNavigation`'s
 * forward-advance step (it owns the deck's natural next-slide computation);
 * this hook only arms the excursion `useSlideNavigation` consults, via the
 * `zoomExcursionRef` both hooks share.
 */
declare function useZoomNavigation(input: UseZoomNavigationInput): UseZoomNavigationResult;
interface UseAudienceModeInput {
  mode: ViewerMode;
  onSetMode: (mode: ViewerMode) => void;
  onSetActiveSlideIndex: (index: number) => void;
  containerRef: React.RefObject<HTMLElement | null>;
  onSnapshot?: (snapshot: PresentationSnapshot) => void;
  /**
   * Raise the end-of-slide-show screen. Called when the presenter ends the
   * session and the browser refuses to close this tab: the audience must see
   * the black end screen, never the editor.
   */
  onPresenterEnded?: () => void;
  /** The host's own snapshot transport (`presenterSession.channel`); read once, on mount. */
  presenterSession?: PptxPresenterSessionOptions;
}
/**
 * When the page was opened with the `#pptx-audience` hash, this hook:
 * 1. Auto-enters fullscreen presentation mode after content loads
 * 2. Follows the presenter through the shared presenter session controller
 * 3. Raises the end screen when the presenter ends the session
 */
declare function useAudienceMode(input: UseAudienceModeInput): void;
interface PresentationTransitionOverlayProps {
  onElementRenderError?: ElementRenderErrorHandler;
  /** The outgoing (old) slide to render in the overlay layer. */
  outgoingSlide: PptxSlide;
  /** Template/master elements that belong to the outgoing slide. */
  templateElements: PptxElement[];
  /** Canvas dimensions (slide width × height in EMU-derived px). */
  canvasSize: CanvasSize;
  /** Transition definition from the incoming slide. */
  transition: PptxSlideTransition;
  /** Resolved transition duration in ms. */
  durationMs: number;
  /**
   * The live stage scale (slide box scale) supplied by `PresentationStage`.
   *
   * Passing it is what keeps the outgoing slide the same size as the incoming
   * one on the very first painted frame. Without it the overlay has to measure
   * itself after mount, and the first frame paints the outgoing slide at its
   * intrinsic (unscaled) size over a full-screen incoming slide - a one-frame
   * flash right after the transition starts.
   */
  scale?: number;
  /**
   * Active Morph plan, when the incoming slide's transition is `morph`.
   *
   * Morph is not a whole-slide effect, so the overlay changes shape when this
   * is present: instead of animating the entire outgoing slide as one block, it
   * paints each outgoing shape separately and glides it onto its counterpart -
   * dissolving into it when its appearance changed, fading out in place when it
   * has none. The incoming halves animate on the live stage underneath (their
   * `incomingAnimations` are already merged into the stage's element states by
   * `usePresentationMode`).
   */
  morphPlan?: MorphTransitionPlan;
  /**
   * The arriving slide, needed only as the render context for the few of its
   * own shapes a morph has to paint above the ghosts (see
   * {@link MorphTransitionPlan.overlayIncomingElements}). Every other
   * transition ignores it.
   */
  incomingSlide?: PptxSlide;
  /**
   * Template/master elements that belong to the INCOMING slide, painted
   * behind it in the arriving layer. Defaults to `templateElements`, which is
   * only right when both slides share a layout: a slide whose layout carries a
   * full-slide picture otherwise lost it the moment a cover began (issue #141).
   */
  incomingTemplateElements?: PptxElement[];
  /** Called when the transition animation completes. */
  onComplete: () => void;
}
declare function PresentationTransitionOverlay(props: PresentationTransitionOverlayProps): React$1.ReactElement;
interface MorphTransitionOverlayProps {
  onElementRenderError?: ElementRenderErrorHandler;
  canvasSize: CanvasSize;
  scale: number;
  morphPlan: MorphTransitionPlan;
  outgoingSlide: PptxSlide;
  /**
   * The arriving slide, needed only as the render context for the few of its
   * own shapes a morph has to paint above the ghosts (see
   * {@link MorphTransitionPlan.overlayIncomingElements}).
   */
  incomingSlide?: PptxSlide;
  /**
   * Forwarded to the root node, exactly like the non-morph overlay root: the
   * parent's fallback size-measurement effect (used when no stage `scale` is
   * supplied) reads `containerRef.current.getBoundingClientRect()`, so this
   * has to land on whichever root actually renders, morph or not.
   */
  containerRef?: React$1.RefObject<HTMLDivElement | null>;
}
declare function MorphTransitionOverlay({ canvasSize, scale, morphPlan, outgoingSlide, incomingSlide, containerRef, onElementRenderError }: MorphTransitionOverlayProps): React$1.ReactElement;
interface SlideLayerProps {
  onElementRenderError?: ElementRenderErrorHandler;
  slide: PptxSlide;
  templateElements: PptxElement[];
  canvasSize: CanvasSize;
}
declare function SlideLayer({ slide: modelSlide, templateElements, canvasSize, onElementRenderError }: SlideLayerProps): React$1.ReactElement;
interface FragmentedTransitionLayerProps {
  onElementRenderError?: ElementRenderErrorHandler;
  layer: FragmentedLayer;
  slide: PptxSlide;
  templateElements: PptxElement[];
  canvasSize: CanvasSize;
  scale: number;
  zIndex: number;
  layerName: 'outgoing' | 'incoming';
}
declare function FragmentedTransitionLayer({ layer, slide, templateElements, canvasSize, scale, zIndex, layerName, onElementRenderError }: FragmentedTransitionLayerProps): React$1.ReactElement;

export { FragmentedTransitionLayer, MIN_TOUCH_TARGET, MorphTransitionOverlay, PresentationTransitionOverlay, SlideLayer, computeToolbarVisibility, useAnimationPlayback, useAnnotationHandlers, useAudienceMode, useAutosave, useBroadcastFollower, useCanvasInteractions, useClipboardHandlers, useCollaborativeHistory, useCollaborativeState, useComments, useContentLifecycle, useDerivedElementState, useDerivedSlideState, useDialogCustomShows, useEditorHistory, useEditorOperations, useElementManipulation, useElementOperations, useExportHandlers, useExportSaveAs, useFindReplace, useFollowMode, useFontInjection, useGroupAlignLayerHandlers, useIOHandlers, useInsertElements, useIsMobile, useKeyboardInsets, useKeyboardShortcutWiring, useKeyboardShortcuts, useLayoutSwitching, useLoadContent, useMergeShapesHandler, useModalDismissDrag, usePointerHandlers, usePresenceTracking, usePresentationAnnotations, usePresentationKeyboard, usePresentationMode, usePresentationSetup, usePresenterWindow, usePrintHandlers, usePropertyHandlers, useRecoveryDetection, useReducedMotion, useRehearsalTimings, useResizablePanels, useSectionOperations, useSerialize, useSheetDismissDrag, useSlideManagement, useSlideNavigation, useSwipeNavigation, useTableOperations, useThemeHandlers, useThemeSwitching, useToolbarVisibility, useTouchGestures, useViewerBuildingBlocks, useViewerCoreState, useViewerDialogs, useViewerIntegration, useViewerOptions, useViewerState, useViewerUIState, useVirtualizedSlides, useYjsDocumentSync, useYjsProvider, useZoomNavigation, useZoomViewport };
export type { AnnotationHandlersResult, AnnotationStroke, AutosaveStatus, CanvasInteractionHandlers, CollaborationContextValue, ConnectionStatus, ContentLifecycleResult, DerivedElementState, DerivedSlideState, EditorHistoryInput, EditorHistoryResult, EditorOperationsResult, ElementManipulationHandlers, ElementOperations, ExportHandlersResult, ExportSaveAsResult, FragmentedTransitionLayerProps, IOHandlersResult, InsertElementHandlers, LayoutSwitchingResult, MergeShapesHandlerInput, MergeShapesHandlers, ModalDismissDrag, ModalDismissDragHandlers, MorphTransitionOverlayProps, PresentationSetupResult, PresentationTool, PresentationTransitionOverlayProps, PrintHandlersResult, PropertyHandlersResult, SectionOperations, SheetDismissDrag, SheetDismissDragHandlers, SlideLayerProps, SlideManagementHandlers, TableOperationHandlers, ThemeHandlersResult, ThemeSwitchingResult, ToolbarVisibility, UseAnimationPlaybackInput, UseAnimationPlaybackResult, UseAnnotationHandlersInput, UseAutosaveInput, UseAutosaveResult, UseBroadcastFollowerInput, UseCanvasInteractionsInput, UseCollaborativeHistoryInput, UseCollaborativeHistoryResult, UseCollaborativeStateInput, UseContentLifecycleInput, UseDerivedElementStateInput, UseDerivedSlideStateInput, UseDialogCustomShowsInput, UseDialogCustomShowsResult, UseEditorOperationsInput, UseElementManipulationInput, UseElementOperationsInput, UseExportHandlersInput, UseExportSaveAsInput, UseFollowModeInput, UseFollowModeResult, UseFontInjectionInput, UseIOHandlersInput, UseInsertElementsInput, UseIsMobileResult, UseKeyboardInsetsResult, UseKeyboardShortcutWiringInput, UseKeyboardShortcutsInput, UseLayoutSwitchingInput, UseLoadContentInput, UseLoadContentResult, UsePointerHandlersInput, UsePresenceTrackingInput, UsePresenceTrackingResult, UsePresentationAnnotationsResult, UsePresentationSetupInput, UsePresenterWindowInput, UsePresenterWindowResult, UsePrintHandlersInput, UsePropertyHandlersInput, UseRecoveryDetectionInput, UseReducedMotionResult, UseRehearsalTimingsInput, UseRehearsalTimingsResult, UseResizablePanelsResult, UseSectionOperationsInput, UseSerializeInput, UseSlideManagementInput, UseSlideNavigationInput, UseSlideNavigationResult, UseSwipeNavigationInput, UseSwipeNavigationResult, UseTableOperationsInput, UseThemeHandlersInput, UseThemeSwitchingInput, UseTouchGesturesInput, UseViewerBuildingBlocksInput, UseViewerCoreStateInput, UseViewerDialogsInput, UseViewerIntegrationInput, UseViewerOptionsResult, UseViewerStateInput, UseYjsDocumentSyncInput, UseYjsProviderInput, UseYjsProviderResult, UseZoomNavigationInput, UseZoomNavigationResult, UserPresence, ViewerBuildingBlocksResult, ViewerCoreState, ViewerDialogsResult, ViewerIntegrationResult, ViewerState, ViewerUIState, VirtualizedSlidesOptions, VirtualizedSlidesResult };
