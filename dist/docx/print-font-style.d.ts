/** Word shears the registered bold face if that family has no bold italic face. */
export declare function usesSyntheticItalic(family: string | undefined, bold: boolean | undefined, italic: boolean | undefined, faces?: Iterable<Pick<FontFace, 'family' | 'weight' | 'style'>> | undefined): boolean;
