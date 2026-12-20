/**
 * Safely sanitise a MathML/SVG markup string.
 *
 * In browser environments DOMPurify ships with `sanitize` ready to go. In
 * non-DOM contexts (node-based tests, SSR without jsdom) there is no
 * sanitizer to run, and the markup can originate from an untrusted OOXML
 * equation, so this fails closed (empty string) rather than passing raw,
 * unsanitised markup through to a caller that injects it as HTML.
 *
 * @param markup - MathML (optionally with embedded SVG) markup to sanitise.
 * @returns The sanitised markup, or `''` when no DOM sanitizer is available.
 */
export declare function sanitizeMathMl(markup: string): string;
//# sourceMappingURL=mathml-sanitize.d.ts.map