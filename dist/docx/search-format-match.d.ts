import type { Mark, Node as ProseMirrorNode, Schema } from 'prosemirror-model';
import { type FindFormatCriteria, type ReplaceFormatPatch } from 'ooxml-core/docx';
import { type EditorLocale } from './localization.js';
/** Checks whether the character (or paragraph) at ProseMirror `pos` satisfies `criteria`. */
export declare function positionMatchesFormat(doc: ProseMirrorNode, pos: number, criteria: FindFormatCriteria): boolean;
/** Applies run-level fields of `patch` to a ProseMirror mark list. */
export declare function applyFormatPatchToMarks(schema: Schema, marks: readonly Mark[], patch: ReplaceFormatPatch): Mark[];
/** Applies paragraph-level fields (`alignment`, `styleId`) of `patch` to paragraph node attrs. */
export declare function applyFormatPatchToParagraphAttrs(attrs: Record<string, unknown>, patch: ReplaceFormatPatch): Record<string, unknown>;
/** Concise human-readable summary of active Find or Replace formatting criteria. */
export declare function formatSummary(locale: EditorLocale, spec: FindFormatCriteria | ReplaceFormatPatch | undefined): string;
