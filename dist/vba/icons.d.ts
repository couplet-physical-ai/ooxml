/**
 * The VBA elements' own small pictures, drawn here (simple geometric shapes on a 20-unit grid,
 * coloured by the stylesheets through `currentColor` and classes) so the shared icon set does not
 * grow for one subpath. Every picture is decorative (`aria-hidden`): the control around it is named.
 *
 * @module vba/icons
 */
import { type TemplateResult } from 'lit';
import type { VbaMsgBoxIcon } from './msgbox-style.js';
import type { VbaModuleKind } from './types.js';
export type VbaGlyph = 'run' | 'stepInto' | 'stepOver' | 'stepOut' | 'pause' | 'breakpoint' | 'condition' | 'clearBreakpoints' | 'reset' | 'module' | 'class' | 'document' | 'form' | 'folder' | 'project' | 'find' | 'undo' | 'redo' | 'remove' | 'explorer' | 'close' | 'collapse' | 'expand';
/** A decorative 20-unit picture; `className` lets a stylesheet size and colour it. */
export declare function vbaGlyph(name: VbaGlyph, className?: string): TemplateResult;
/** The glyph a module of `kind` shows in the Project Explorer. */
export declare function moduleGlyph(kind: VbaModuleKind): TemplateResult;
/** The MsgBox icon, named for assistive technology by `label`. */
export declare function msgBoxIcon(icon: VbaMsgBoxIcon, label: string): TemplateResult;
