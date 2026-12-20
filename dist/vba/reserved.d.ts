/**
 * The words VBA reserves ([MS-VBAL] 3.3.5.2): statement and marker keywords, operators, special
 * forms, type names, literals and reserved names. A macro or module may not be called one of these.
 * Lower-cased; compare a lower-cased name.
 *
 * @module vba/reserved
 */
export declare const VBA_RESERVED_WORDS: ReadonlySet<string>;
/** True when `name` is one of VBA's reserved words (any case). */
export declare function isVbaReservedWord(name: string): boolean;
