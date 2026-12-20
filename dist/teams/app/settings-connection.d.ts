import type { TeamsServerConfig } from 'ooxml-core/teams';
/** One ICE server per line: `urls[,urls] [username credential]`. */
export declare function parseIceLines(text: string): unknown[];
export declare const iceToText: (config: TeamsServerConfig) => string;
