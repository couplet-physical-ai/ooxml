import { type WordArtText } from 'ooxml-core/drawingml';
export interface WordArtLabels {
    heading: string;
    text: string;
    placeholder: string;
    style: (index: number) => string;
    transform: string;
    preview: string;
    locale: string;
    confirm: string;
    cancel: string;
    close: string;
}
export declare function pickWordArt(host: HTMLElement | ShadowRoot, labels: WordArtLabels, initial?: WordArtText): Promise<WordArtText | undefined>;
