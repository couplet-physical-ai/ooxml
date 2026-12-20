import { type Workbook } from 'ooxml-core/xlsx';
export declare function shapeStyleTiles(workbook: Workbook | undefined, translate: (key: string, vars?: {
    n: number;
}) => string): {
    id: string;
    section: string;
    label: string;
    preview: string;
}[];
export declare const pictureStyleTiles: {
    id: string;
    label: string;
    preview: string;
}[];
export declare const wordArtStyleTiles: (translate: (key: string, vars: {
    n: number;
}) => string) => {
    id: string;
    label: string;
    preview: string;
}[];
