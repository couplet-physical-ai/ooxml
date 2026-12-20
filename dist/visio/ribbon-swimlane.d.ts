/**
 * Visio's contextual Cross-Functional Flowchart tab (Microsoft's "Create a cross-functional
 * flowchart"): Insert (Swimlane, Separator), Arrange (Direction turns the flowchart on its side,
 * Rotate Lane Labels) and Design
 * (Style, Show Title Bar, Show Separator Bar). It shows while a flowchart's frame, a lane or a
 * shape in a lane is selected (`viewer-contextual-tabs.ts`); `viewer-swimlanes.ts` keeps its
 * state and availability.
 */
export declare function buildSwimlanePanel(doc: Document, panel: HTMLElement): void;
