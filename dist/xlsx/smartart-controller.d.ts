import { type DiagramDesignCommandKey } from 'ooxml-core/diagram/ui';
import { type Command, type EditorContext } from 'ooxml-core/xlsx/ui';
/** The command id of a SmartArt Design command (`smartart.addAfter`, ...). */
export declare const smartArtCommandId: (key: DiagramDesignCommandKey) => string;
/** Creates the editor's SmartArt controller; its text pane goes beside the grid. */
export declare function createSmartArtController(ctx: EditorContext): {
    element: HTMLElement;
    refresh: () => void | undefined;
    relocalize: () => void | undefined;
    /** A new workbook: the pane closes. */
    reset: () => void | undefined;
};
/** The SmartArt Design commands and Insert > SmartArt. */
export declare function smartArtCommands(): Command[];
