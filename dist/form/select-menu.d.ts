/**
 * Pure helpers of `office-ui-select` (choice data, popup placement, keyboard stepping). Moved
 * from pptx-viewer (`packages/shared/src/web-components/select-menu.ts`). The markup is the
 * element's own `render()`.
 */
/** Mutations that can change a select's value, labels or font preview. */
export declare const SELECT_OPTION_ATTRIBUTES: string[];
/** The flattened option data the popup renders. */
export interface SelectChoice {
    value: string;
    label: string;
    disabled: boolean;
    hidden: boolean;
    group: string;
    displayLabel?: string;
    description?: string;
    fontFamily?: string;
}
/** Flatten `<option>` children, keeping optgroup labels and disabled or hidden state. */
export declare function collectSelectChoices(options: HTMLOptionElement[]): SelectChoice[];
/**
 * Prefer below the trigger, flipping above when that offers more room. Margins, the gap and the
 * height cap come from `--office-space-2`, `--office-space-1` and `--office-select-max-height`
 * (`--office-font-picker-max-height` for a font family picker).
 */
export declare function positionSelectMenu(menu: HTMLElement, trigger: HTMLElement, host: HTMLElement): void;
/** The next enabled, visible option when moving with the arrow keys (wrapping). */
export declare function nextSelectActive(choices: SelectChoice[], active: number, step: number): number;
/** Options a PageUp/PageDown press moves, like the visible rows of a native listbox. */
export declare const SELECT_PAGE_SIZE = 8;
/** Jump a page of options up (-1) or down (+1), clamped to the nearest enabled option. */
export declare function pageSelectActive(choices: SelectChoice[], active: number, direction: 1 | -1): number;
