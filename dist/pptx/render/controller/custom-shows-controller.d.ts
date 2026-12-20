/**
 * The Custom Shows dialog (Slide Show > Custom Slide Show > Custom Shows), as a headless
 * controller: the list of shows with New, Edit, Copy and Remove, and for the selected show
 * PowerPoint's two lists (slides in the presentation on the left, slides in the custom show on
 * the right) with Add, Remove and Move Up/Down.
 *
 * It edits a draft of the shows through the core operations in
 * `ooxml-core/pptx/editor/render/custom-show-operations`; nothing reaches the deck until the
 * binding calls {@link CustomShowsController.result} on OK. A binding maps {@link
 * CustomShowsDialogView} onto its template and calls the actions; it keeps no show logic.
 *
 * @module render/controller/custom-shows-controller
 */
import type { PptxCustomShow, PptxSlide } from 'ooxml-core/pptx';
import type { PptxController } from './controller.js';
/** The dialog's state; replaced (never mutated) on every action. */
export interface CustomShowsState {
    /** The draft shows. */
    readonly shows: readonly PptxCustomShow[];
    /** Ids of shows removed in this session (their jumps are cleared on OK). */
    readonly removedIds: readonly string[];
    /** The show being edited, or null. */
    readonly selectedId: string | null;
    /** Presentation-list selection, as slide relationship ids. */
    readonly leftSelected: readonly string[];
    /** Show-list selection, as positions in the selected show. */
    readonly rightSelected: readonly number[];
}
/** One slide row of either list. */
export interface CustomShowsSlideRow {
    readonly rId: string;
    /** 1-based number in the presentation. */
    readonly number: number;
    /** The slide's title text, when it has one. */
    readonly title: string;
    readonly selected: boolean;
    /** Position in the show list (right list only). */
    readonly position?: number;
}
/** Everything a template needs to draw the dialog. */
export interface CustomShowsDialogView {
    readonly shows: readonly {
        id: string;
        name: string;
        slideCount: number;
        selected: boolean;
    }[];
    readonly selected: {
        id: string;
        name: string;
    } | null;
    readonly presentationSlides: readonly CustomShowsSlideRow[];
    readonly showSlides: readonly CustomShowsSlideRow[];
    readonly canEdit: boolean;
    readonly canAdd: boolean;
    readonly canRemoveSlides: boolean;
    readonly canMoveUp: boolean;
    readonly canMoveDown: boolean;
}
/** What OK commits. */
export interface CustomShowsResult {
    readonly shows: PptxCustomShow[];
    /** The slides with jumps into removed shows cleared, or undefined when none changed. */
    readonly slides: PptxSlide[] | undefined;
    readonly removedIds: readonly string[];
}
export interface CustomShowsController extends PptxController<CustomShowsState> {
    /** Draft `New`: a show with the given name and no slides, selected for editing. */
    create(name: string): void;
    /** Draft `Copy` of the selected show. */
    copySelected(name?: string): void;
    /** Draft `Remove` of the selected show. */
    removeSelected(): void;
    rename(name: string): void;
    select(id: string | null): void;
    toggleLeft(rId: string): void;
    toggleRight(position: number): void;
    /** `Add >>`: append the selected presentation slides (in deck order, from `slides`) to the show. */
    addSelected(slides: readonly PptxSlide[]): void;
    /** Add one slide regardless of the selection (double-click). */
    addSlide(rId: string): void;
    /** `Remove`: drop the selected entries from the show. */
    removeSelectedSlides(): void;
    moveUp(): void;
    moveDown(): void;
    /** The view for `slides` (read live, so edits to the deck show). */
    view(slides: readonly PptxSlide[]): CustomShowsDialogView;
    /** The draft to commit, with jumps into removed shows cleared from `slides`. */
    result(slides: readonly PptxSlide[]): CustomShowsResult;
}
/** Create the dialog controller over the deck's current shows. */
export declare function createCustomShowsController(initial: readonly PptxCustomShow[], selectedId?: string | null): CustomShowsController;
//# sourceMappingURL=custom-shows-controller.d.ts.map