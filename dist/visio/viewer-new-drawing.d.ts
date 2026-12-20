import { type VisioTemplateId } from 'ooxml-core/visio/ui';
/** File New and its shortcut share the element's source lifecycle. */
export declare function wireNewDrawing(root: ShadowRoot, create: (template?: VisioTemplateId) => Promise<void>, busy: () => boolean, announce: (message: string) => void): {
    run(template?: VisioTemplateId): void;
    dispose(): void;
};
