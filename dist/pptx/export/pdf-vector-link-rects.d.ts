import type { LinkItem } from 'ooxml-core/pdf/write';
type LinkRect = LinkItem['rect'];
/** Join touching ranges on one line without covering an unlinked gap or another line. */
export declare function joinLinkRects(a: LinkRect, b: LinkRect, writingMode: string): LinkRect | undefined;
export {};
//# sourceMappingURL=pdf-vector-link-rects.d.ts.map