import type { CollabSession } from 'ooxml-core/collab/light';
import { Plugin } from 'prosemirror-state';
import { type EditorLocale } from './localization.js';
export { yjsPresenceProfile } from './presence-profile.js';
export declare function yjsPresence(session: CollabSession, locale: () => EditorLocale): Plugin<any>;
