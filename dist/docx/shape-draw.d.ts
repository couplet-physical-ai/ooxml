import { Plugin } from 'prosemirror-state';
/** Which shape the next drag on the page draws (set from Insert > Shapes), shared by the editor. */
export declare class ShapeTool {
    private current;
    private readonly listeners;
    get preset(): string | undefined;
    arm(preset: string): void;
    disarm(): void;
    onChange(listener: () => void): () => void;
}
/** The plugin that turns a drag on the page into a shape while `tool` is armed. */
export declare function shapeDrawPlugin(tool: ShapeTool): Plugin;
