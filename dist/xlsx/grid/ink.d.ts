import { type InkObject } from 'ooxml-core/xlsx';
import type { Box } from 'ooxml-core/xlsx/ui';
import type { GridView } from './grid-view.js';
export declare function paintInk(view: GridView, node: HTMLElement, ink: InkObject, box: Box): void;
