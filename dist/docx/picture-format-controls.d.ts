import type { Node as ProseMirrorNode } from 'prosemirror-model';
import { type EditorLocale } from './localization.js';
export declare function pictureFormatGroups(): HTMLElement[];
export declare function pictureSizeControls(): HTMLElement;
export declare function syncPictureControls(panel: HTMLElement, node: ProseMirrorNode | null, locale: EditorLocale): void;
