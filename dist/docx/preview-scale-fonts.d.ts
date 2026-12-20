import type { RunFormatting } from 'ooxml-core/docx';
/** Closed previews have no editor lifecycle. Keep only weak element references while fonts load. */
export declare function refreshPreviewScaleWithFonts(element: HTMLElement, text: string, formatting: RunFormatting, family: string | undefined): void;
