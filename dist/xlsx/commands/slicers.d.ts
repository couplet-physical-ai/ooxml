import { type Command, type EditorContext } from 'ooxml-core/xlsx/ui';
/** Slicer sizes offered by the Size controls, in inches (typed values are accepted too). */
export declare const SLICER_SIZE_OPTIONS: string[];
export declare const slicerStyleGalleryItems: (ctx: EditorContext) => {
    id: string;
    label: string;
    preview: string;
}[];
export declare function slicerCommands(): Command[];
