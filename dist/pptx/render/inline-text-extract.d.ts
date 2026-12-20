/**
 * `inline-text-extract` - read the plain text of a contenteditable inline-edit
 * surface back out, translating `<br>` and block-element boundaries into `\n`
 * (contenteditable normalises Enter into nested blocks or `<br>` depending on
 * the browser). Extracted from the byte-for-byte-equivalent Svelte
 * (`editor/inline-text.ts`) and Vanilla (`editor/inline-text-editor.ts`)
 * copies of `readEditableText` / `walk`.
 */
export declare function readEditableText(root: Node): string;
//# sourceMappingURL=inline-text-extract.d.ts.map