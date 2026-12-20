/** Container Format margins: none, the editor's narrow and normal margins and the wide one. */
export declare const CONTAINER_MARGINS: readonly [string, number][];
/**
 * Picture Format: Adjust, Picture Styles (the Home controls), Arrange and Size.
 */
export declare function buildPictureFormatPanel(doc: Document, panel: HTMLElement): void;
/**
 * Container Format: Size (Margins, Fit to Contents and Automatic Resize, then the Width and
 * Height boxes), Container Styles (Fill, Line, Effects), Membership (Lock Container) and Arrange.
 */
export declare function buildContainerFormatPanel(doc: Document, panel: HTMLElement): void;
/**
 * Chart Design: the chart editor's entry points (the same one a double-click opens), Arrange and
 * Size. Chart commands are enabled while the chart is selected on an editable drawing.
 */
export declare function buildChartDesignPanel(doc: Document, panel: HTMLElement): void;
