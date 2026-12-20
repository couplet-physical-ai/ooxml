import type { Command } from 'ooxml-core/xlsx/ui';
import type { EditorContext } from 'ooxml-core/xlsx/ui';
import { type RibbonControl, type RibbonMenuItem } from 'ooxml-core/xlsx/ui';
import { type MenuEntry } from './popover.js';
export interface RenderScope {
    ctx: EditorContext;
    doc: Document;
    /** Refresh hooks, run on every `requestRender`. */
    updates: Array<() => void>;
    /** Command ids the host hid (`hiddenActions`). */
    isHidden(id: string): boolean;
}
export declare const el: <K extends keyof HTMLElementTagNameMap>(doc: Document, tag: K, className?: string) => HTMLElementTagNameMap[K];
/** `Bold (Ctrl+B)` tooltip text for a command. */
export declare const tooltip: (ctx: EditorContext, command: Command) => string;
/** Marks a control with its command id (hidden actions, Tell me, KeyTips, Customize Ribbon). */
export declare function tagCommand(node: HTMLElement, command: Command): void;
/** A command button: `large` stacks a 28px icon over its caption; small shows a 16px icon. */
export declare function commandButton(scope: RenderScope, command: Command, options?: {
    size?: 'large' | 'small';
    showLabel?: boolean;
    toggle?: boolean;
    caption?: boolean;
}): HTMLButtonElement;
/** Menu entries for spec items; items whose command is not registered are left out. */
export declare function menuEntries(scope: RenderScope, items: RibbonMenuItem[]): MenuEntry[];
/** Renders a control, or null when its command is not registered. */
export declare function renderControl(scope: RenderScope, control: RibbonControl, inStack?: boolean): HTMLElement | null;
