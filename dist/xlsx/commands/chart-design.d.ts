import { type EditorContext } from 'ooxml-core/xlsx/ui';
export declare function chartColorGallerySections(ctx: EditorContext): {
    title?: string;
    columns: number;
    tileWidth: number;
    tileHeight: number;
    items: {
        id: string;
        label: string;
        preview: string;
        applied: boolean;
    }[];
}[];
export declare const chartColorGalleryItems: (ctx: EditorContext) => {
    id: string;
    label: string;
    preview: string;
    applied: boolean;
}[];
export declare function chartStyleGallerySections(ctx: EditorContext): {
    title?: string;
    columns: number;
    tileWidth: number;
    tileHeight: number;
    items: {
        id: string;
        label: string;
        preview: string;
        applied: boolean;
    }[];
}[];
export declare const chartStyleGalleryItems: (ctx: EditorContext) => {
    id: string;
    label: string;
    preview: string;
    applied: boolean;
}[];
export declare function chartQuickLayoutGallerySections(ctx: EditorContext): {
    title?: string;
    columns: number;
    tileWidth: number;
    tileHeight: number;
    items: {
        id: string;
        label: string;
        preview: string;
        applied: boolean;
    }[];
}[];
export declare const chartQuickLayoutGalleryItems: (ctx: EditorContext) => {
    id: string;
    label: string;
    preview: string;
    applied: boolean;
}[];
