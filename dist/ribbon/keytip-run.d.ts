/**
 * The second level of Office KeyTips for products that derive their tips from a ribbon panel: give
 * each visible command a key (the product's own Office keys where the command exists, otherwise two
 * letters of its label, never the prefix of another), show a badge over each and run the one whose
 * letters are typed. Word and Excel use the same loop and differ only in the key table and in how a
 * control is found and operated, so those stay with the product.
 */
export interface KeyTipTarget {
    /** The letters or digits to type; empty before {@link assignKeyTips}. */
    key: string;
    /** The element the badge sits under. */
    element: HTMLElement;
    /** What the tip does: open the control, or click it. */
    activate(): void;
}
/**
 * Makes every key unique and unambiguous. A key that is already set stays unless an earlier one
 * clashes with it (Office's own keys differ per tab, so two commands can share one); the others get
 * two letters from `label(target)`, then a number.
 */
export declare function assignKeyTips(targets: readonly KeyTipTarget[], label: (target: KeyTipTarget) => string): void;
/**
 * Shows fixed badges over `targets` (in `root`, so product CSS styles them through `className`) and
 * runs the one whose letters are typed. Escape, a pointer press or a key with no match ends it;
 * `onDone` runs after any end. Returns a function that stops it.
 */
export declare function runKeyTips(root: HTMLElement, targets: readonly KeyTipTarget[], onDone: () => void, className: string): () => void;
