import { type EquationTools } from 'ooxml-core/math';
/** Loads the tools; the editor and galleries call this before they first run. */
export declare function loadEquationKit(): Promise<EquationTools>;
/** The loaded tools; only for code that runs after `loadEquationKit` resolved. */
export declare function equationKit(): EquationTools;
