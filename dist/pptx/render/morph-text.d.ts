/**
 * Text tokenization and token matching for word/character-level morph transitions.
 *
 * @module render/morph-text
 */
import type { PptxElement } from 'ooxml-core/pptx';
import type { MorphTextToken, MorphTextTokenPair } from './morph-types.js';
/**
 * Tokenize element text into word or character tokens with estimated positions.
 *
 * Character mode splits on individual characters (respecting multi-byte),
 * while word mode splits on whitespace boundaries. Positions are normalised
 * to the 0-1 range within the text frame.
 *
 * @param element - The element whose text content to tokenize.
 * @param mode - Whether to split by "word" or "character".
 * @returns An array of tokens with estimated positions and style metadata.
 */
export declare function tokenizeText(element: PptxElement, mode: 'word' | 'character'): MorphTextToken[];
/**
 * Match text tokens between source and destination for text morphing.
 *
 * Uses a simple LCS-like approach: match tokens with identical text first,
 * then pair remaining tokens by position proximity, and mark the rest as
 * appearing/disappearing (null on one side).
 *
 * @param fromTokens - Tokens from the outgoing element.
 * @param toTokens - Tokens from the incoming element.
 * @returns Paired tokens, including unmatched ones with null on one side.
 */
export declare function matchTextTokens(fromTokens: MorphTextToken[], toTokens: MorphTextToken[]): MorphTextTokenPair[];
//# sourceMappingURL=morph-text.d.ts.map