import { type ViewerController, type ViewerState } from './controller.js';
import { type DiagramTool } from './diagram-tool.js';
/** Every label a custom toolbar may show; each has an entry in every Visio locale. */
export declare const DIAGRAM_TOOLBAR_LABEL_KEYS: readonly ['Undo', 'Redo', 'Fit to Window', 'Page', 'Zoom In', 'Zoom Out', 'Duplicate', 'Group', 'Ungroup', 'Delete', 'Cut', 'Copy', 'Paste', 'Find', 'Previous Result', 'Next Result', 'Shapes', 'Pointer Tool', 'Rectangle', 'Ellipse', 'Line', 'Freeform', 'Arc', 'Pencil', 'Text', 'Connector', 'Open', 'Page Setup', 'Options', 'Share'];
export type DiagramToolbarLabelKey = (typeof DIAGRAM_TOOLBAR_LABEL_KEYS)[number];
export type DiagramToolbarLabels = Readonly<Record<DiagramToolbarLabelKey, string>>;
/** What the host may do with the diagram right now: 'view' also covers legacy, source-less files. */
export type DiagramMode = 'edit' | 'view';
/**
 * Dialogs are host-owned, as in the PowerPoint building blocks: the library never opens one in
 * surface mode. A workflow whose callback is omitted reports not-enabled (`canOpen...` is false
 * and no `onOpen...` is returned).
 */
export interface DiagramToolbarHostCallbacks {
    onOpenFile?: (() => void) | undefined;
    onOpenPageSetup?: (() => void) | undefined;
    onOpenSettings?: (() => void) | undefined;
    onOpenShareDialog?: (() => void) | undefined;
}
export interface DiagramToolSummary {
    readonly id: DiagramTool;
    readonly label: string;
    readonly active: boolean;
}
/** Whether the diagram can be edited at all: host permission and a source-backed drawing. */
export declare function diagramMode(state: Pick<ViewerState, 'canEdit' | 'edit'>): DiagramMode;
export declare function diagramToolbarProps(controller: ViewerController, fit: () => void, locale?: string, callbacks?: DiagramToolbarHostCallbacks): {
    labels: Readonly<Record<"Arc" | "Connector" | "Copy" | "Cut" | "Delete" | "Duplicate" | "Ellipse" | "Find" | "Fit to Window" | "Freeform" | "Group" | "Line" | "Next Result" | "Open" | "Options" | "Page" | "Page Setup" | "Paste" | "Pencil" | "Pointer Tool" | "Previous Result" | "Rectangle" | "Redo" | "Shapes" | "Share" | "Text" | "Undo" | "Ungroup" | "Zoom In" | "Zoom Out", string>>;
    mode: DiagramMode;
    canEdit: boolean;
    pageIndex: number;
    pages: {
        id: string;
        name: string;
    }[];
    zoom: number;
    selection: readonly import("ooxml-core/visio/ui").VisioShapeSelection[];
    /** Every action's availability and, when unavailable, its failure code. */
    actions: Readonly<Record<import("./building-blocks-actions.js").DiagramActionId, import("./building-blocks-actions.js").DiagramActionState>>;
    canUndo: boolean;
    canRedo: boolean;
    canDuplicate: boolean;
    canGroup: boolean;
    canUngroup: boolean;
    canDelete: boolean;
    canCut: boolean;
    canCopy: boolean;
    canPaste: boolean;
    /** Whether the shape-creation tools and the shapes pane may add shapes. */
    canDraw: boolean;
    canZoomIn: boolean;
    canZoomOut: boolean;
    tool: DiagramTool;
    tools: DiagramToolSummary[];
    search: {
        query: string;
        resultCount: number;
        activeIndex: number;
        truncated: boolean;
    };
    onPageChange: (index: number) => void;
    onZoomChange: (zoom: number) => void;
    onZoomIn: () => void;
    onZoomOut: () => void;
    onFit: () => void;
    onUndo: () => Promise<void>;
    onRedo: () => Promise<void>;
    onDuplicate: () => Promise<void>;
    onGroup: () => Promise<void>;
    onUngroup: () => Promise<void>;
    onDelete: () => Promise<void>;
    onCut: () => Promise<void>;
    onCopy: () => Promise<void>;
    onPaste: () => Promise<void>;
    onToolChange: (tool: DiagramTool) => void;
    onTextChange: (pageId: string, shapeId: string, text: string) => Promise<void>;
    onSearchChange: (query: string) => void;
    onNextSearchResult: () => void;
    onPreviousSearchResult: () => void;
    canOpenFile: boolean;
    canOpenPageSetup: boolean;
    canOpenSettings: boolean;
    canOpenShareDialog: boolean;
    onOpenFile?: () => void;
    onOpenPageSetup?: () => void;
    onOpenSettings?: () => void;
    onOpenShareDialog?: () => void;
};
export type DiagramToolbarProps = ReturnType<typeof diagramToolbarProps>;
