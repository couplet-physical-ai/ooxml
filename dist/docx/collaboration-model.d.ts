import type { DocumentModel } from 'ooxml-core/docx';
import { CollaborationAuthority, type CollaborationAuthorityConfig } from 'ooxml-core/docx/ui';
/** Build a reference authority using exactly the shared editor's document schema. */
export declare function createCollaborationAuthority(model: DocumentModel, options: Omit<CollaborationAuthorityConfig, 'doc'>): CollaborationAuthority;
