import { type EditorContext } from 'ooxml-core/xlsx/ui';
import { type OfficeUiChartFormatPane } from '../chart/format-pane.js';
export declare function createChartFormatPane(ctx: EditorContext): {
    element: OfficeUiChartFormatPane;
    refresh: () => void;
    relocalize: () => void;
    openArea: (arg: unknown) => void;
    openSeries: (arg: unknown) => void;
    openTarget: (arg: unknown) => void;
};
