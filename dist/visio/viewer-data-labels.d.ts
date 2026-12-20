import type { VisioDataGraphicItem, VisioDataGraphicKind } from 'ooxml-core/visio/ui';
/** Display type of a data graphic by the command (or dialog value) that makes it. */
export declare const GRAPHIC_KINDS: Record<string, VisioDataGraphicKind>;
export declare const KIND_LABELS: string[];
export declare const POSITION_LABELS: string[];
export declare const kindLabel: (kind: VisioDataGraphicKind) => string;
/** One line of the Edit Data Graphic list: the display type, the field and where it sits. */
export declare const itemLabel: (item: VisioDataGraphicItem, fieldLabel: string) => string;
