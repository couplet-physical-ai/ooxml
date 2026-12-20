/** Host-computed aliases keep legacy overrides compatible without masking inherited Office tokens. */
export declare const themeTokenText: string;
/**
 * The shell stylesheet (tokens, chrome, ribbon, popups, backstage) for the shadow root. Bare
 * `var(--office-x)` reads get the token's default, so derived tokens resolve where they are read.
 */
export declare const editorStyleText: string;
