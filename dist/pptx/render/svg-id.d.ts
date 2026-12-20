/**
 * `value` as text that is safe inside an SVG id and every `url(#id)` or `href="#id"` reference.
 *
 * Browsers percent-decode a reference's fragment but not the id it looks for, so an element id
 * holding `%` (as one built from an encoded part name does) would miss its own def. Each other
 * character becomes `_<hex>_`, `_` included, so two different values never share a token.
 */
export declare function svgIdToken(value: string): string;
