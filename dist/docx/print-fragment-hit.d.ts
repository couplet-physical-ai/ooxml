import type { LayoutFragment } from 'ooxml-core/docx/layout';
export interface PrintFragmentHit {
    element: HTMLElement;
    fragment: LayoutFragment;
}
/** Returns undefined for old layout results that do not include fragment source ranges. */
export declare function resolveFragmentClick(fragments: PrintFragmentHit[], clientX: number): number | undefined;
