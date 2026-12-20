/**
 * Test-only in-memory {@link PptxAiBridge} implementation. Not referenced by any
 * build entry point, so it is never bundled into the published package; it
 * exists purely so the AI unit tests can exercise reads, navigation, and the
 * three write choke points against a synthetic deck.
 */
import type { PptxCoreProperties, PptxSection, PptxSlide, PptxTheme } from 'ooxml-core/pptx';
import type { PptxAiBridge } from './bridge.js';
/** A recorded history entry produced by a write choke point. */
export interface RecordedEdit {
    label: string;
    slideCount: number;
}
/** Build a minimal text element. */
export declare function textElement(id: string, text: string): PptxSlide['elements'][number];
/** Build a minimal slide with the given elements. */
export declare function makeSlide(index: number, elements: PptxSlide['elements']): PptxSlide;
/** A configurable mock bridge plus the history/navigation it records. */
export interface MockBridge extends PptxAiBridge {
    edits: RecordedEdit[];
    navigations: number[];
    selections: {
        slideIndex: number;
        elementIds: string[];
    }[];
}
/** Create a mock bridge over a synthetic 2-slide deck (overridable). */
export declare function makeMockBridge(initial?: {
    slides?: PptxSlide[];
    theme?: PptxTheme;
    sections?: PptxSection[];
    coreProperties?: PptxCoreProperties;
}): MockBridge;
//# sourceMappingURL=mock-bridge.d.ts.map