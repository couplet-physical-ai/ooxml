/**
 * The built-in action groups and the one call that registers all of them on a session.
 *
 * @module render/building-blocks/groups
 */
import type { PptxBuildingBlockSession } from '../session.js';
import type { DigitalSignaturesPort, DocumentPropertiesPort, FontEmbeddingPort, PasswordProtectionPort } from './file-dialog-groups.js';
import type { CustomShowsPort, SetUpSlideShowPort, ShortcutsPort } from './show-dialog-groups.js';
export * from './file-dialog-groups.js';
export * from './show-dialog-groups.js';
/** The port of every built-in group, as a binding supplies them (each read at call time). */
export interface BuildingBlockGroupPorts {
    passwordProtection: PasswordProtectionPort;
    documentProperties: DocumentPropertiesPort;
    fontEmbedding: FontEmbeddingPort;
    digitalSignatures: DigitalSignaturesPort;
    setUpSlideShow: SetUpSlideShowPort;
    customShows: CustomShowsPort;
    shortcuts: ShortcutsPort;
}
/** The `actions` keys of the built-in groups, which every binding's `actions` carries. */
export declare const BUILDING_BLOCK_GROUP_IDS: readonly ['passwordProtection', 'documentProperties', 'fontEmbedding', 'digitalSignatures', 'setUpSlideShow', 'customShows', 'broadcast', 'shortcuts'];
/** Register every built-in group on `session`; returns the function that unregisters them. */
export declare function registerBuildingBlockGroups(session: Pick<PptxBuildingBlockSession, 'register'>, ports: BuildingBlockGroupPorts): () => void;
//# sourceMappingURL=index.d.ts.map