import * as ooxml_ui_pptx from 'ooxml-ui/pptx';
import { CollaborationFailure, CollaborationRole, CollaborationConfig, HistoryTheme, ViewportFitOptions, HostFont, CanvasSize as CanvasSize$1, ElementRenderErrorHandler, DocumentStorage, CloudFileProvider, ViewerAutosaveStatus, AutosaveRecord, ConnectionStatus as ConnectionStatus$1, VectorPdfExportResult, ViewerTheme, ThemeCatalogEntry, AccountAuthConfig, CollaborationInput, GoogleFontsOption, ListConversionScope, ToolbarActionId, RibbonAddInTab, ViewerCustomization, PptxLoadLimits, PptxPresenterSessionOptions, PowerPointViewerAPI, ViewerCustomizationApi, BorrowedCollaborationAwareness } from 'ooxml-ui/pptx';
export { CollaborationConfig, CollaborationRole, ElementClipboardPayload, ExternalCollaborationAwareness, ExternalCollaborationSession, ExternalCollaborationSnapshot, SessionDeck, ShapeAdjustmentDragState, ShapeAdjustmentHandleDescriptor, ViewerMode, clearAudienceContent, forgetSessionDeck, getSessionTabId, loadAudienceContent, loadSessionDeck, rememberSessionDeck, restoreSessionDeck, storeAudienceContent } from 'ooxml-ui/pptx';
import { UpdateRefusalCode, CollaborationWriteBackState, CollaborationState } from 'ooxml-core/collab';
export { CollaborationState } from 'ooxml-core/collab';
import { PptxAiConfig } from 'ooxml-ui/pptx/ai';
export { PptxAiBridge, PptxAiConfig, PptxAiConnection, PptxAiContextStrategy, PptxAiToolName, PptxAiWritePolicy } from 'ooxml-ui/pptx/ai';
import { PptxAiAssistant } from 'ooxml-ui/pptx/ai/host';
export { PptxAiAssistant } from 'ooxml-ui/pptx/ai/host';
import * as React from 'react';
import React__default, { ReactNode, ReactElement, RefObject } from 'react';
import * as pptx from 'ooxml-core/pptx';
import { PptxAnimationPreset, ConnectorArrowType, PptxSlide, PptxElement, XmlObject, PptxCoreProperties, PptxElementAnimation, ShapeStyle, PptxSlideTransition, StrokeDashType, PptxNativeAnimation, PptxThemePreset, PptxThemeColorScheme, PptxThemeFontScheme, PptxHandler, PptxData } from 'ooxml-core/pptx';
import { LocaleCatalogEntry } from 'ooxml-ui/pptx/i18n';
import * as Y from 'yjs';
import { Doc } from 'yjs';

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

/** What the viewer passes `translate`: exactly the params of the call. */
interface PptxTranslateParams {
  readonly defaultValue?: string;
  readonly count?: number;
  readonly [name: string]: unknown;
}
/**
 * A host translator for {@link PptxI18nProvider}: the text for a viewer key (`pptx.*`) in the
 * host's active language. Return the key itself, an empty string, `null` or `undefined` for "no
 * translation": the viewer then shows its built-in English text.
 */
type PptxTranslate = (key: string, params?: PptxTranslateParams) => string | null | undefined;
/**
 * Union of all shape preset types that the viewer can insert or render.
 * Maps to OOXML `a:prstGeom` preset values (e.g. "rect", "ellipse").
 * Includes basic shapes, arrows, connectors, and freeform paths.
 */
type SupportedShapeType = 'rect' | 'roundRect' | 'ellipse' | 'triangle' | 'rtTriangle' | 'diamond' | 'cylinder' | 'parallelogram' | 'trapezoid' | 'pentagon' | 'hexagon' | 'octagon' | 'chevron' | 'star5' | 'star6' | 'star8' | 'plus' | 'heart' | 'cloud' | 'sun' | 'moon' | 'pie' | 'plaque' | 'teardrop' | 'line' | 'rtArrow' | 'leftArrow' | 'upArrow' | 'downArrow' | 'connector' | 'freeform';
/**
 * Connector geometry presets corresponding to OOXML `a:prstGeom` connector types.
 * Determines the routing style (straight, bent with N segments, or curved).
 */
type ConnectorGeometryType = 'straightConnector1' | 'bentConnector2' | 'bentConnector3' | 'bentConnector4' | 'bentConnector5' | 'curvedConnector2' | 'curvedConnector3' | 'curvedConnector4' | 'curvedConnector5';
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
/** Axis-aligned bounding box for an element, used for hit-testing and alignment. */
interface ElementBounds {
  minX: number;
  minY: number;
  maxX: number;
  maxY: number;
}
/**
 * Geometry data for rendering a connector line as an SVG path.
 * Includes start/end coordinates, the SVG path data string,
 * and optional marker (arrowhead) identifiers.
 */
interface ConnectorPathGeometry {
  startX: number;
  startY: number;
  endX: number;
  endY: number;
  pathData: string;
  d?: string;
  viewBox?: string;
  startMarkerId?: string;
  endMarkerId?: string;
}
/** A named preset shape style used in the Quick Styles gallery. */
interface ShapeQuickStyle {
  name: string;
  style: Partial<ShapeStyle>;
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
/** What `onLoad` reports: the same detail the Svelte and vanilla bindings send. */
interface ViewerLoadDetail {
  slideCount: number;
  canvasSize: CanvasSize$1;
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
/** A shape preset entry used in the toolbar shape insertion palette. */
interface ShapePreset {
  type: SupportedShapeType;
  label: string;
  icon: React__default.ReactNode;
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
/** A single parsed table cell with its position, text content, and computed CSS style. */
interface ParsedTableCell {
  rowIndex: number;
  columnIndex: number;
  text: string;
  style: React__default.CSSProperties;
  rawCell: XmlObject;
}
/** Complete parsed table data including row/column structure and all cells. */
interface ParsedTableData {
  rowCount: number;
  columnCount: number;
  rows: XmlObject[];
  columnPercentages: number[];
  cells: ParsedTableCell[];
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
/** Alignment direction for distributing/aligning multiple selected elements on the slide. */
type SlideAlignment = 'left' | 'center' | 'right' | 'top' | 'middle' | 'bottom';
/** Identifies one of the ribbon-style toolbar tabs (home, insert, text, etc.). */
type ToolbarSection = 'file' | 'home' | 'insert' | 'text' | 'arrange' | 'draw' | 'design' | 'transitions' | 'animations' | 'slideShow' | 'record' | 'review' | 'view' | 'help';
/** The active drawing/inking tool selected in the Draw toolbar tab. */
type DrawingTool = 'select' | 'pen' | 'highlighter' | 'eraser' | 'freeform';
/** A single entry in the keyboard shortcuts help panel. */
interface ShortcutReferenceItem {
  actionKey: string;
  shortcut: string;
}
/** An accessibility audit finding (missing alt text, reading order issues, etc.). */
interface AccessibilityIssue {
  slideIndex: number;
  elementId?: string;
  severity: 'error' | 'warning' | 'info';
  message: string;
}
/** Dropdown option for selecting a connector geometry type. */
interface ConnectorGeometryOption {
  value: ConnectorGeometryType;
  label: string;
}
/** Dropdown option for selecting a connector arrowhead style. */
interface ConnectorArrowOption {
  value: ConnectorArrowType;
  label: string;
}
/** Dropdown option for selecting a stroke dash pattern. */
interface StrokeDashOption {
  value: StrokeDashType;
  label: string;
}
/** Dropdown option for selecting a slide transition type. */
interface SlideTransitionOption {
  value: NonNullable<PptxSlideTransition['type']>;
  label: string;
}
/** Dropdown option for selecting an animation effect preset. */
interface AnimationPresetOption {
  value: Exclude<PptxAnimationPreset, 'none'>;
  label: string;
}
interface PowerPointViewerProps extends ViewportFitOptions {
  /** PowerPoint content as Uint8Array */
  content: Uint8Array;
  /**
   * Licensed fonts supplied by the host application (no fonts are bundled): font files as
   * `{ family, data, bold?, italic? }`, `{ family, src }` URL sources, or ready `FontFace`s.
   * They are registered before a loaded deck is shown, offered in the ribbon's font pickers,
   * embedded in the vector PDF export, and removed when the list changes or the viewer unmounts.
   * A new array of the same entries registers nothing again.
   */
  fonts?: readonly HostFont[];
  /** Original file path, used for autosave recovery */
  filePath?: string;
  /**
   * Display name of the open document, shown in the PowerPoint-style title
   * bar (e.g. "quarterly-review.pptx"). Falls back to a generic label.
   */
  fileName?: string;
  /** Callback when content has unsaved changes */
  onDirtyChange?: (isDirty: boolean) => void;
  onContentChange?: (content: Uint8Array) => void;
  /** Callback when active slide changes */
  onActiveSlideChange?: (slideIndex: number) => void;
  /** Fired before following a link; return false to cancel its default action. */
  onHyperlinkClick?: ooxml_ui_pptx.HyperlinkClickHandler;
  /** Callback when the viewer mode changes (e.g. edit to present). */
  onModeChange?: (mode: ooxml_ui_pptx.ViewerMode) => void;
  /** Callback when the zoom level changes. */
  onZoomChange?: (zoom: number) => void;
  /**
   * Ribbon Display Options, the starting mode: `always` docks the tabs and commands above the
   * slide (the default), `tabs` shows only the tab row (a chosen tab lays its commands over the
   * slide until a press elsewhere or Escape), `fullScreen` hides the title bar and the ribbon
   * until the strip at the top is pressed. Changing it later applies the mode without calling
   * `onRibbonDisplayChange`.
   */
  ribbonDisplay?: ooxml_ui_pptx.RibbonDisplayMode;
  /**
   * Called when the user picks a Ribbon Display Option (the menu, Ctrl+F1, a double click on a
   * tab). Not called when the host changes `ribbonDisplay`.
   */
  onRibbonDisplayChange?: (mode: ooxml_ui_pptx.RibbonDisplayMode) => void;
  /** Callback when element selection changes. */
  onSelectionChange?: (elementIds: string[]) => void;
  /** Callback when the total slide count changes (slide added/deleted). */
  onSlideCountChange?: (count: number) => void;
  /**
   * Fired each time a presentation finishes loading without an error, with the slide count
   * and canvas size.
   */
  onLoad?: (detail: ViewerLoadDetail) => void;
  /** Fired once per distinct load failure, and for each failed Save / Save As, with a human-readable message. */
  onError?: (message: string) => void;
  /**
   * Reports a slide element omitted after a render or lifecycle error, on every surface of the
   * viewer (canvas, thumbnails, slide show, reading view, previews). Defaults to
   * `console.error(error, context)`, also used when this callback throws.
   */
  onElementRenderError?: ElementRenderErrorHandler;
  /**
   * Host override for the File ▸ Open action. When provided, the built-in
   * native file picker is bypassed and this is invoked instead; the host is
   * then responsible for supplying a new `content` buffer. When omitted, the
   * viewer opens its own picker and loads the chosen presentation in place.
   */
  onOpenFile?: () => void;
  /** Whether editing actions are enabled */
  canEdit?: boolean;
  /**
   * Makes the deck read-only (default `false`). It is the inverse of the edit switch: true wins
   * over it, false only lifts this restriction, so editing still needs the edit switch and
   * is never granted over a collaboration `viewer` role or `capabilities.edit`.
   */
  readOnly?: boolean;
  /**
   * Recovery autosave: after an edit the deck is re-serialised (always as a
   * plain, unencrypted package, because recovery has no password) and stashed
   * in the shared IndexedDB store keyed by {@link filePath}. It is a crash-
   * safety net and never replaces the user's real Save: the document stays
   * dirty. On load, a newer snapshot is offered back through a recovery prompt.
   *
   * **The prop is a policy ceiling; the title-bar AutoSave toggle is the user's
   * preference inside it.** `false` turns autosave off and makes the toggle
   * inert (a user cannot switch on what the application forbade). `true` or
   * omitted permits it, and the toggle decides, defaulting to on. Identical in
   * all five bindings; see `resolveAutosaveActivation` in `pptx-viewer-shared`.
   *
   * @default true
   */
  autosave?: boolean;
  /**
   * Recovery cadence in milliseconds. An explicit value is a host policy and is
   * honoured as given; omit it to follow the user's File > Options > Save >
   * "Save AutoRecover information every N minutes" (two minutes by default).
   */
  autosaveIntervalMs?: number;
  /**
   * Host-owned storage (`DocumentStorage` from `ooxml-core/embedding`). When set,
   * Save and Save As hand the bytes to `storage.save()` instead of downloading
   * them, and recovery autosave snapshots go to the storage's recovery methods
   * (`readRecovery` / `writeRecovery` / `clearRecovery`) instead of IndexedDB
   * when it provides them.
   */
  storage?: DocumentStorage;
  /**
   * Cloud places for File > Open (OneDrive through `createOneDriveFileProvider` from
   * `ooxml-core/embedding/onedrive`, or a provider of your own). When non-empty, the Open page
   * lists "This device" and one place per provider. A file opened from a place loads like a
   * normal open (read-only when the service does not allow editing, or when `canEdit` /
   * `readOnly` already forbid it); File > Save, Save As and recovery of that document go to the
   * file's own storage instead of `storage`, until another document is loaded.
   */
  fileProviders?: readonly CloudFileProvider[];
  /** Fired with the serialised deck each time a recovery autosave snapshot is written. */
  onAutosave?: (content: Uint8Array) => void;
  /** Fired when the user enables or disables autosave (title bar or File > Options). */
  onAutosaveToggle?: (enabled: boolean) => void;
  /** Fired on every autosave lifecycle transition (`idle`, `saving`, `saved`, `error`). */
  onAutosaveStatus?: (status: ViewerAutosaveStatus) => void;
  /**
   * Fired when a recovery snapshot left by a previous session is found for this deck. The
   * built-in recovery prompt is shown as well.
   */
  onAutosaveRecovery?: (record: AutosaveRecord) => void;
  /** Fired after any committed document edit (move, resize, text, undo, redo, ...). */
  onChange?: () => void;
  /** Fired with the changed fields when the user saves the document properties dialog. */
  onPropertiesChange?: (updates: Partial<PptxCoreProperties>) => void;
  /** Fired with the new speaker-notes text when the user edits the notes of a slide. */
  onNotesUpdate?: (notes: string) => void;
  /** Fired when presentation (slide show) mode is entered (`true`) or left (`false`). */
  onPresentationChange?: (presenting: boolean) => void;
  /** Fired on every collaboration connection-status transition. */
  onCollaborationStatus?: (status: ConnectionStatus$1) => void;
  /**
   * Fired after a vector PDF export (File > Export > PDF) that approximated something: the
   * elements drawn as pictures, substituted fonts and the rest, as codes with params. The user
   * also sees one notice in the toast stack.
   */
  onPdfExportReport?: (result: VectorPdfExportResult) => void;
  /** Optional class name */
  className?: string;
  /**
   * Display name used as the author for comments and annotations.
   * Falls back to `collaboration.userName` when collaborating, or `'You'`.
   */
  authorName?: string;
  /**
   * Theme configuration for customising the viewer's appearance.
   *
   * Accepts partial color overrides, a custom border-radius, and
   * arbitrary CSS custom properties. Unset values fall back to the
   * built-in dark theme.
   *
   * @example
   * ```tsx
   * <PowerPointViewer
   *   content={bytes}
   *   theme={{
   *     colors: { primary: "#6366f1", background: "#0f172a" },
   *     radius: "0.75rem",
   *   }}
   * />
   * ```
   *
   * @see {@link ViewerTheme} for the full type definition.
   */
  theme?: ViewerTheme;
  /**
   * Initial key into `availableThemes` (or the built-in `THEME_CATALOG`) for
   * File > Options > Appearance. Ignored once the user picks a different
   * entry in that session, and always overridden by the `theme` prop when
   * both are supplied. Falls back to a persisted `localStorage` choice, then
   * `'default'`.
   */
  defaultThemeKey?: string;
  /**
   * Theme choices offered by File > Options > Appearance. Defaults to the
   * shared `THEME_CATALOG` (default/light/vermilionLight/vermilionDark).
   */
  availableThemes?: ThemeCatalogEntry[];
  /**
   * Called when the user picks a theme from File > Options > Appearance.
   * When provided, the host owns persisting the choice (the viewer will not
   * also write it to `localStorage`); otherwise the viewer persists it via
   * the shared `writeStoredViewerPrefs` helper.
   */
  onThemeChange?: (key: string) => void;
  /**
   * Initial locale code for File > Options > Language. Falls back to a persisted `localStorage`
   * choice, then `'en'`. Ignored inside a `PptxI18nProvider`, whose `locale` is the language.
   * Without a provider it applies only while the viewer reads a configured react-i18next
   * instance; with neither (for example `pptx-react-viewer/no-i18next` on its own) the viewer
   * shows its built-in English text and ignores it.
   */
  defaultLocale?: string;
  /**
   * Locale choices offered by File > Options > Language. Without a provider they default to the
   * codes registered on the host's `react-i18next` instance, and have no effect when the viewer
   * reads no configured instance (see `defaultLocale`). Inside a `PptxI18nProvider` there is no
   * default: pass two or more, together with `onLocaleChange`, to show the Language category.
   */
  availableLocales?: LocaleCatalogEntry[];
  /**
   * Called when the user picks a language from File > Options > Language. When provided, the
   * host owns applying and persisting the choice; otherwise the viewer applies and persists it
   * itself. Inside a `PptxI18nProvider` the host always owns the language: without this callback
   * the Language category is left out. Without a provider, when the viewer reads no configured
   * react-i18next instance (see `defaultLocale`), the Language category is left out and this is
   * never called.
   */
  onLocaleChange?: (code: string) => void;
  /**
   * Optional hook point for File > Account's sign-in section. Disabled by
   * default (renders nothing extra); pass `{ enabled: true, onSignIn }` to
   * surface a real sign-in flow.
   */
  accountAuth?: AccountAuthConfig;
  /**
   * Optional real-time collaboration configuration.
   *
   * When provided, the viewer enables collaborative editing with live
   * cursors, user presence indicators, and CRDT-based state sync via Yjs.
   * Requires `yjs` and `y-websocket` peer dependencies.
   *
   * @example
   * ```tsx
   * <PowerPointViewer
   *   content={bytes}
   *   collaboration={{
   *     roomId: "my-room-123",
   *     serverUrl: "wss://collab.example.com",
   *     userName: "Alice",
   *     userColor: "#6366f1",
   *   }}
   * />
   * ```
   */
  collaboration?: CollaborationInput;
  /**
   * Callback invoked when the user starts a collaboration session from the
   * Share dialog. The host app should use this to set the `collaboration`
   * prop with the returned config.
   */
  onStartCollaboration?: (config: CollaborationConfig) => void;
  /**
   * Callback invoked when the user stops a collaboration session from the
   * Share dialog. The host app should clear the `collaboration` prop.
   */
  onStopCollaboration?: () => void;
  /**
   * Reports the shared `CollaborationState` (the contract Word, Excel and Visio
   * use): called when a session starts or stops (the off state), and when its
   * connection status, synced flag or people change. Works for viewer-owned and
   * host-owned (`collaboration.session`) sessions; unchanged states are not repeated.
   */
  onCollaborationChange?: (state: CollaborationState) => void;
  /**
   * Default values for the Share dialog fields. The host app should provide
   * these to control the session name, user display name, and server URL.
   * If omitted, the Share dialog fields will be empty and require user input.
   *
   * @example
   * ```tsx
   * <PowerPointViewer
   *   shareDefaults={{
   *     roomId: "session-abc123",
   *     userName: "Alice",
   *     serverUrl: "ws://localhost:1234",
   *   }}
   * />
   * ```
   */
  shareDefaults?: {
    roomId?: string;
    userName?: string;
    serverUrl?: string;
  };
  /**
   * Opt in to the Three.js SmartArt renderer. When `true`, SmartArt diagrams
   * render as extruded 3D blocks on a WebGL canvas instead of flat SVG.
   * Requires the optional `three` peer dependency; when it is not installed
   * (or the diagram has no geometry), the viewer transparently falls back to
   * the SVG `SmartArtRenderer`. Default `false`.
   */
  smartArt3D?: boolean;
  /**
   * Opt in to the interactive Three.js surface-chart renderer. When `true`,
   * `surface`/`surface3D` charts render as a WebGL mesh
   * instead of the static SVG isometric
   * projection. Chart marks are not selectable/draggable in this mode.
   * Requires the optional `three` peer dependency; when it is not installed
   * (or the chart has no plottable grid), the viewer transparently falls back
   * to the SVG surface renderer. Default `false`.
   */
  surfaceChart3D?: boolean;
  /**
   * Opt in to the interactive Three.js bar3D-chart renderer. When `true`,
   * `bar3D` charts render as real box meshes instead of the flat SVG oblique-projection
   * illusion. Chart marks are not selectable/draggable in this mode.
   * Requires the optional `three` peer dependency; when it is not installed
   * (or the chart has no plottable grid, or it is a horizontal 3-D Bar), the
   * viewer transparently falls back to the flat SVG bar3D renderer. Default
   * `false`.
   */
  barChart3D?: boolean;
  /**
   * Opt in to the interactive Three.js line3D-chart renderer. When `true`,
   * `line3D` charts render as a real tube-path mesh per
   * series, one per depth ("series") plane,
   * instead of the flat SVG oblique-projection illusion. Chart marks are not
   * selectable/draggable in this mode. Requires the optional `three` peer
   * dependency; when it is not installed (or the chart has no plottable
   * grid), the viewer transparently falls back to the flat SVG line3D
   * renderer. Default `false`.
   */
  lineChart3D?: boolean;
  /**
   * Opt in to the interactive Three.js area3D-chart renderer. When `true`,
   * `area3D` charts render as a real tube path + filled
   * ribbon mesh per series, one per depth ("series") plane, instead of the flat SVG oblique-projection illusion.
   * Chart marks are not selectable/draggable in this mode. Requires the
   * optional `three` peer dependency; when it is not installed (or the chart
   * has no plottable grid), the viewer transparently falls back to the flat
   * SVG area3D renderer. Default `false`.
   */
  areaChart3D?: boolean;
  /**
   * Opt in to the interactive Three.js pie3D-chart renderer. When `true`,
   * `pie3D` charts render as real wedge meshes instead of the flat SVG oblique-projection
   * illusion. Chart marks are not selectable/draggable in this mode.
   * Requires the optional `three` peer dependency; when it is not installed
   * (or the chart has no plottable series), the viewer transparently falls
   * back to the flat SVG pie3D renderer. Default `false`.
   */
  pieChart3D?: boolean;
  /**
   * Zero-based slide shown after each load, clamped into the deck. Default
   * `0`. Changing it later does not move the current slide; it applies to
   * the next load.
   */
  initialSlide?: number;
  /**
   * Google Fonts fallback for deck fonts that are neither installed nor
   * embedded. Unset: File > Options > Trust Center > "Download fonts that
   * are not installed or embedded" decides (on by default: the viewer
   * loads them from `fonts.googleapis.com`). Any other value locks that
   * option: off for `false` or an invalid `baseUrl`, on for a mirror.
   * `false`: no request goes to Google (`fonts.googleapis.com` or
   * `fonts.gstatic.com`); text uses installed, embedded or fallback fonts.
   * `{ baseUrl }`: requests go to a self-hosted mirror of the Google Fonts
   * CSS2 API instead, so the user's browser never contacts Google. An
   * invalid `baseUrl` disables the fallback (with a console warning).
   */
  googleFonts?: GoogleFontsOption;
  /**
   * How far Bullets / Numbering reach from a bare caret (no text selected).
   * `'paragraph'` (default, PowerPoint behaviour): only the caret's paragraph
   * changes. `'list'` (Word / Google Docs behaviour): when the caret's
   * paragraph is already a list item and the command switches it between
   * bullets and numbering, every adjacent item of that list converts with it.
   * A range selection always affects only the paragraphs it touches.
   */
  listConversionScope?: ListConversionScope;
  /**
   * Show the editor chrome: title bar, ribbon and toolbar, protected-view
   * and read-only banners, the mobile toolbar and the status bar. Default
   * `true`; `false` leaves the canvas (and the thumbnail pane, if shown).
   */
  showToolbar?: boolean;
  /**
   * Show the slide thumbnail pane. Default `true`. The pane still follows
   * the user's own collapse toggle and the `slidesPane` customisation panel.
   */
  showThumbnails?: boolean;
  /**
   * Show the compatibility warning toast stack after a load. Default `true`.
   * `false` hides the stack only; the warnings are still collected.
   */
  showCompatibilityToasts?: boolean;
  /**
   * Hide individual toolbar buttons and/or ribbon tabs instead of the whole
   * toolbar. Accepts any mix of button ids (`share`, `broadcast`, `export`,
   * `undo`, `redo`, `record`, `notes`, `fullscreen`, `zoom`, `navigation`)
   * and ribbon-tab ids (`file`, `home`, `insert`, `draw`, `design`,
   * `transitions`, `animations`, `slideShow`, `record`, `review`, `view`,
   * `help`). `zoom` and `navigation` each hide their whole control cluster
   * (zoom in/out/fit; previous/next slide), not each sub-button. `record`
   * is shared between the quick-access Record button and the Record ribbon
   * tab: hiding it hides both. Omitted or empty hides nothing (default,
   * fully backward compatible).
   *
   * @example
   * ```tsx
   * <PowerPointViewer content={bytes} hiddenActions={['share', 'broadcast', 'record']} />
   * ```
   */
  hiddenActions?: ToolbarActionId[];
  /**
   * Ribbon tabs the host adds after Help, as an Office add-in does. Each
   * command runs its `run` callback and dispatches a bubbling
   * `office-ribbon-add-in` DOM event (`{ tab, command }`) from the viewer. A
   * tab cannot take the id of a built-in tab, and a drop-down (`items`) is
   * drawn as its items. The desktop ribbon shows them; the phone toolbar does not.
   *
   * @example
   * ```tsx
   * <PowerPointViewer
   *   content={bytes}
   *   ribbonAddIns={[{ id: 'reports', label: 'Reports', groups: [
   *     { label: 'Export', commands: [{ id: 'export', label: 'Export', run: exportReport }] },
   *   ] }]}
   * />
   * ```
   */
  ribbonAddIns?: readonly RibbonAddInTab[];
  /**
   * Opt in to the built-in AI assistant. When provided, a Sparkles toggle
   * appears in the toolbar and opens a chat panel; when omitted, no AI icon
   * renders and no AI code is loaded (the panel and its `@ai-sdk/react`
   * dependency are `React.lazy`-imported only on first open).
   *
   * Pass a plain `PptxAiConfig` (supported and not deprecated), or the opaque
   * handle `createAiAssistant(config)` returns (from `pptx-react-viewer/ai`, the
   * opt-in entry that brings the chat panel). Both open the same panel. Only a
   * value from `createAiAssistant` is read as a handle; any other value is a
   * plain config, which the viewer does not validate. The config supplies the
   * model connection (a backend `endpoint`, an in-browser `model`, or a custom
   * `transport`) plus optional tool allow/deny lists and a write policy.
   * Requires the optional `ai` and `@ai-sdk/react` peers.
   *
   * @example
   * ```tsx
   * import { createAiAssistant } from 'pptx-react-viewer/ai';
   *
   * const assistant = createAiAssistant({ connection: { kind: 'endpoint', api: '/api/chat' } });
   * <PowerPointViewer content={bytes} ai={assistant} />
   * ```
   *
   * @see {@link PptxAiConfig}
   */
  ai?: PptxAiConfig | PptxAiAssistant;
  /**
   * Framework-neutral UI customisation. See docs/pptx/guide/customization.md.
   * Unioned with `hiddenActions`. A new object replaces the whole
   * customisation, including edits made through the handle helpers.
   */
  /** Initial inspector visibility; omitted preserves the desktop/mobile default. */
  inspectorInitiallyOpen?: boolean;
  customization?: ViewerCustomization;
  /**
   * Host switch for content a deck links from another server (http(s)
   * relationship targets): pictures, picture fills and bullets, video, audio
   * and poster frames. `false`: none of it is fetched. `true`: it is allowed.
   * Either value locks File > Options > Trust Center > "Allow external
   * content" to match; unset keeps the user's choice there. Google Fonts
   * requests are separate (see `googleFonts`).
   * A change applies from the next load.
   */
  allowExternalContent?: boolean;
  /**
   * Bounds on the work loading a deck may do, for hosts that show untrusted
   * decks: `maxInputBytes`, `maxUncompressedBytes`, `maxEntries`, `maxSlides`
   * and `maxShapes` (see `PptxLoadLimits`). Unset keeps the core defaults
   * (500 MiB inflated, 65,536 ZIP entries, no other limit). A deck over a
   * limit shows the load-error screen with the limit and the deck's value.
   * A change applies from the next load.
   */
  limits?: PptxLoadLimits;
  /**
   * The host's own hand-off for the audience window, for a viewer in an
   * opaque-origin sandboxed frame (no IndexedDB, no BroadcastChannel):
   * `storeDeck` / `loadDeck` carry the deck, `channel` the snapshots and
   * `audienceUrl` names the page the audience window opens. Set it on the
   * presenter's and the audience page's viewer; an audience viewer given no
   * `content` loads its deck through `loadDeck`. Unset keeps IndexedDB,
   * BroadcastChannel and this page's address. Read when the viewer mounts.
   */
  presenterSession?: PptxPresenterSessionOptions;
}
interface PowerPointViewerHandle extends FileViewerHandle, PowerPointViewerAPI, ViewerCustomizationApi {
  getContent: () => Promise<Uint8Array>;
}

declare function getAnimationInitialStyle(preset: PptxAnimationPreset | undefined, nativeAnimation?: PptxNativeAnimation): React__default.CSSProperties;
/**
 * Root React component for the PowerPoint viewer/editor.
 *
 * Accepts binary `.pptx` content and renders a full-featured editor with
 * slide canvas, toolbar, inspector panels, presentation mode, and more.
 *
 * Uses `forwardRef` to expose a `PowerPointViewerHandle` for imperative
 * access (e.g. serialising the current content for saving).
 */
declare const PowerPointViewer: React.ForwardRefExoticComponent<PowerPointViewerProps & React.RefAttributes<PowerPointViewerHandle>>;
interface PptxI18nProviderProps {
  /**
   * Translates a viewer key; see {@link PptxTranslate}. Keep it referentially stable (a
   * module-level function or `useCallback`): the viewer re-translates, re-rendering and re-running
   * every translated effect, whenever `translate` or `locale` changes. To pick up messages loaded
   * later for the same language, pass a new function.
   */
  readonly translate: PptxTranslate;
  /**
   * The host's active language: what the viewer reports and File > Options > Language shows as
   * selected. A change re-translates the viewer, also when `translate` stays the same.
   */
  readonly locale: string;
  readonly children?: ReactNode;
}
/**
 * Translates every viewer component below it (`PowerPointViewer` and the standalone building
 * blocks) through the host's own i18n library instead of react-i18next. A `PowerPointViewer`
 * reads the provider nearest above it; a provider rendered inside the viewer is ignored, so the
 * whole viewer shares one language. React only: the other bindings translate through their
 * framework's i18n library or a `messages` dictionary.
 */
declare function PptxI18nProvider({ translate, locale, children }: PptxI18nProviderProps): ReactElement;

/** The session nonce of an audience tab (`#pptx-audience&nonce=<uuid>`), or null. */
declare function parseAudienceNonce(): string | null;
/** Returns true if the current page was opened as an audience tab. */
declare function isAudienceTab(): boolean;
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

interface CollaborationProviderProps {
  /** Collaboration config, or `undefined`/omitted while no session is active. */
  config?: CollaborationConfig;
  canvasWidth: number;
  canvasHeight: number;
  children: React__default.ReactNode;
}
declare function CollaborationProvider({ config, canvasWidth, canvasHeight, children }: CollaborationProviderProps): React__default.ReactElement;
interface RemoteUserCursorsProps {
  /** Presence data for remote users. */
  remoteUsers: UserPresence[];
  /** The slide index the local user is currently viewing. */
  activeSlideIndex: number;
  /** Canvas width in CSS px (for SVG viewBox). */
  canvasWidth: number;
  /** Canvas height in CSS px (for SVG viewBox). */
  canvasHeight: number;
}
declare function RemoteUserCursors({ remoteUsers, activeSlideIndex, canvasWidth, canvasHeight }: RemoteUserCursorsProps): React__default.ReactElement | null;
interface UserAvatarBarProps {
  /** Remote user presence data. */
  remoteUsers: UserPresence[];
  /** Local user display name. */
  localUserName: string;
  /** Local user's colour. */
  localUserColor: string;
  /** Local user's avatar URL. */
  localUserAvatar?: string;
  /** Connection status. */
  status: ConnectionStatus;
  /** Maximum visible avatars before showing overflow (default: 5). */
  maxVisible?: number;
}
declare function UserAvatarBar({ remoteUsers, localUserName, localUserColor, localUserAvatar, status, maxVisible }: UserAvatarBarProps): React__default.ReactElement | null;
interface CollaborationStatusIndicatorProps {
  /** Current WebSocket connection status. */
  status: ConnectionStatus;
  /** Number of connected users (including local). */
  connectedCount: number;
  /** Why the session failed to start; its sentence is the pill's tooltip in the error state. */
  failure?: CollaborationFailure | null;
  /** Callback to retry the connection (shown for error state). */
  onRetry?: () => void;
}
declare function CollaborationStatusIndicator({ status, connectedCount, failure, onRetry }: CollaborationStatusIndicatorProps): React__default.ReactElement;

export { CollaborationProvider, CollaborationStatusIndicator, PowerPointViewer, PptxI18nProvider, RemoteUserCursors, UserAvatarBar, getAnimationInitialStyle, isAudienceTab, parseAudienceNonce, useCollaborativeHistory, useCollaborativeState, usePresenceTracking, useThemeSwitching, useYjsProvider };
export type { AccessibilityIssue, AnimationPresetOption, CanvasContextMenuState, CanvasSize, CollaborationContextValue, CollaborationStatusIndicatorProps, ConnectionStatus, ConnectorArrowOption, ConnectorGeometryOption, ConnectorGeometryType, ConnectorPathGeometry, DragState, DrawingTool, EditorHistorySnapshot, ElementBounds, ElementContextMenuAction, ElementContextMenuState, FileViewerHandle, MarqueeSelectionState, ParsedTableCell, ParsedTableData, PowerPointViewerHandle, PowerPointViewerProps, PptxI18nProviderProps, PptxTranslate, PptxTranslateParams, PresentationAnimationRuntime, RemoteUserCursorsProps, ResizeHandle, ResizeState, ShapePreset, ShapeQuickStyle, ShortcutReferenceItem, SlideAlignment, SlideSectionGroup, SlideTransitionOption, StrokeDashOption, SupportedShapeType, TableCellEditorState, ThemeSwitchingResult, ToolbarSection, UseCollaborativeHistoryResult, UseCollaborativeStateInput, UsePresenceTrackingResult, UseThemeSwitchingInput, UserAvatarBarProps, UserPresence };
