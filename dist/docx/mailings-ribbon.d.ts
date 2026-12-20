import type { EditorCore } from './editor-core.js';
import { type LocalizationKey } from './localization.js';
export type MailingsCommand = 'start' | 'envelopes' | 'labels' | 'updateLabels' | 'source' | 'recipients' | 'highlight' | 'address' | 'greeting' | 'field' | 'rules' | 'match' | 'preview' | 'first' | 'previous' | 'next' | 'last' | 'find' | 'check' | 'finish';
export declare function buildMailings(panel: HTMLElement): void;
export interface MailingsState {
    count: number;
    record: number;
    hasFields: boolean;
    hasSource: boolean;
    preview: boolean;
    highlight: boolean;
    busy: boolean;
}
export declare function mailingsReason(core: EditorCore, key: MailingsCommand, state?: MailingsState | undefined): LocalizationKey | undefined;
export declare function syncMailingsRibbon(core: EditorCore): void;
