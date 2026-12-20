export interface EditorAddIn {
    id: string;
    label: string;
    open: () => void;
}
export declare function editorAddIns(scope: ParentNode): EditorAddIn[];
