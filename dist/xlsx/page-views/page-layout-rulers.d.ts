import { type PageViewLayout } from 'ooxml-core/xlsx';
/** Redraws both rulers for `layout` at zoom `z`; `pad` is the canvas padding around the pages. */
export declare function paintRulers(doc: Document, horizontal: HTMLElement, vertical: HTMLElement, layout: PageViewLayout, z: number, pad: number): void;
