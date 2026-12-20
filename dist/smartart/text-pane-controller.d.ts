import { type DiagramDesignCommandKey, type DiagramHostNode, type DiagramNodeEdit } from 'ooxml-core/diagram/ui';
import { type OfficeSmartArtTextNode, type OfficeSmartArtTextPaneLabels } from './smartart-text-pane.js';
export interface SmartArtTextPaneHost {
    /** The selected diagram's nodes in tree order, or undefined when no SmartArt is selected. */
    nodes(): readonly DiagramHostNode[] | undefined;
    /**
     * Applies one command to the selected diagram. Returns the node it created or acted on, `''`
     * when it changed the diagram without one, and undefined when nothing changed.
     */
    edit(edit: DiagramNodeEdit): string | undefined;
    /** Typing in a line (hosts may join keystrokes into one undo step). */
    setText(id: string, text: string): void;
    /** The pane opened or closed (the host refreshes its ribbon and focus). */
    toggled(open: boolean): void;
}
type TextPane = HTMLElement & {
    nodes: OfficeSmartArtTextNode[];
    selected: string | null;
    closable: boolean;
    labels: Partial<OfficeSmartArtTextPaneLabels>;
    focusSelected(): void;
};
/** One product's text pane and the node the SmartArt Design commands act on. */
export declare class SmartArtTextPaneController {
    private readonly host;
    readonly pane: TextPane;
    private paneOpen;
    /** The node the text pane (and so Add Shape, Promote...) acts on. */
    private current;
    /**
     * `pane` adopts an `<office-ui-smartart-text-pane>` the product placed before this module
     * loaded (it loads with the SmartArt engine on first use); without one a new pane is created.
     */
    constructor(doc: Document, host: SmartArtTextPaneHost, className: string, pane?: HTMLElement);
    get open(): boolean;
    /** Opens or closes the pane (Text Pane toggle); focuses its current line on opening. */
    setOpen(open: boolean): void;
    /** Puts the pane on a node (a newly inserted diagram's first node, for example). */
    select(nodeId: string | null): void;
    /** The node commands act on: the text pane's, else the diagram's last node. */
    currentNode(): string | undefined;
    /**
     * Runs a SmartArt Design node command on the current node; returns false for the commands that
     * are not node edits (`textPane`, `changeLayout`) or when nothing is selected.
     */
    runCommand(key: DiagramDesignCommandKey): boolean;
    private apply;
    /** Shows the pane for the selected diagram while it is open, with its current outline. */
    sync(): void;
    /** Translated pane strings; `t` looks up the shared SmartArt UI keys. */
    setLabels(t: (key: string) => string): void;
    /** A new document: no current node, and the pane closed. */
    reset(): void;
}
export {};
