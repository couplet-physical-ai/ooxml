import { type VbaOfficeHost } from 'ooxml-core/vba/run';
import type { ViewerController } from './controller.js';
/** Resolve handles again after a source-backed edit, which replaces the entire drawing model. */
export declare function drawingVbaHost(controller: ViewerController, name: () => string, editable: () => boolean, signal: AbortSignal): VbaOfficeHost;
