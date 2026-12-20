import type { AutoCorrectOptions } from 'ooxml-core/docx';
export type WordProofingOptions = Required<AutoCorrectOptions> & {
    spellCheck: boolean;
};
export declare const WORD_PROOFING_DEFAULTS: Readonly<WordProofingOptions>;
export declare function isWordProofingKey(key: string): key is keyof WordProofingOptions;
