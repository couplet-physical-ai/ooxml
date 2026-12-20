/**
 * Helpers for the forced-colours stylesheet audit (`forced-colors.test.ts`): CSS specificity and
 * the CSS a module keeps in template strings. Test-only; nothing in the package imports this.
 */
export type Specificity = [ids: number, classes: number, elements: number];
/** CSS specificity of one complex selector, following Selectors Level 4. */
export declare function specificity(selector: string): Specificity;
/**
 * The text of every template literal in a module that reads as CSS (a `selector { property: ... }`
 * block), with each `${...}` replaced by `x`. Comments and ordinary strings are skipped.
 */
export declare function cssInTypeScript(source: string): string;
