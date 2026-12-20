import { type EquationInputFormat } from 'ooxml-core/math';
/** Where `text` stands at `caret` inside normal text (`"..."` or `\text{...}`), if it does. */
export declare function normalTextAround(text: string, caret: number, format: EquationInputFormat): [number, number] | undefined;
/**
 * The selected text as it goes into the first placeholder of `template`. In UnicodeMath more than
 * one operand is bracketed to stay one argument, unless the placeholder already sits inside a
 * bracket or a matrix cell (a Bracket structure must not double its brackets).
 */
export declare function placeholderArgument(template: string, selected: string, format: EquationInputFormat): string;
/**
 * A structure's linear text with each placeholder that is the argument of a build-up operator
 * grouped (`〖⬚〗/〖⬚〗`), so whatever is typed in its place stays that argument (`a+b` in a
 * numerator) when the text builds up again. Placeholders already in a bracket or a cell stay bare.
 */
export declare function groupPlaceholders(text: string): string;
