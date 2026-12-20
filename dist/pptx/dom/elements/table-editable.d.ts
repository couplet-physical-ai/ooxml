import type { TablePptxElement } from 'ooxml-core/pptx';
import type { ElementRenderContext } from '../types.js';
/**
 * Add React/Vue-parity column and row drag-resize handles to a rendered
 * table. Ported from Vue's `TableResizeOverlay.vue`: the boundary lines drawn
 * here are purely visual (`pointer-events: none`, so a touch tap always
 * reaches the cell underneath for double-tap-to-edit); the container's
 * `mousedown` proximity-hit-tests against the live boundary positions to
 * start a drag, exactly mirroring the Vue container-delegation approach
 * rather than Angular's per-handle pointer targets (which would block that
 * touch passthrough). The pure redistribution/clamp math lives in
 * `pptx-viewer-shared` (`render/table-resize.ts`), shared with every binding.
 */
export declare function enableTableResize(container: HTMLElement, table: HTMLTableElement, element: TablePptxElement, context: ElementRenderContext): void;
//# sourceMappingURL=table-editable.d.ts.map