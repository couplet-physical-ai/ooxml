/**
 * Office KeyTips: press and release Alt to show letter badges on ribbon controls, then type a
 * badge to activate it. Products annotate controls only:
 * - `data-keytip="H"` marks a control (one or two characters);
 * - `data-keytip-panel="home-panel"` on a control (a ribbon tab) makes the controls inside the
 *   element with that id the next level after it is activated.
 * First-level tips are those not inside any `[data-keytip-level]` container; a panel element
 * carries `data-keytip-level` so its tips only appear after its tab. Escape steps back a level;
 * Alt, a click or focus leaving the scope exits. Disabled controls show dimmed and never run.
 * Badges render in a `popover` top layer, so containment and overflow never misplace them.
 */
export interface KeyTipsHandle {
    /** Whether badges are currently shown. */
    readonly active: boolean;
    /** Show the first level, as Alt does; for products that also start KeyTips from F10. */
    start(): void;
    /** Hide the badges. */
    stop(): void;
    dispose(): void;
}
type Root = ShadowRoot | HTMLElement;
export declare function attachKeyTips(scope: Root): KeyTipsHandle;
export {};
