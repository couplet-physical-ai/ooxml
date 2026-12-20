/**
 * The Office chrome's looks. `data-office-theme` picks the palette (light, dark, auto); the look,
 * `data-office-look` on the same scope, picks shape, elevation and density and never a colour.
 * The default look is today's flat chrome. `cards` floats the chrome regions (ribbon, thumbnail
 * rail, canvas, notes, side pane) as rounded, shadowed cards on a workspace background, with
 * rounder controls, pill switchers and a roomier Format pane.
 *
 * Elements in shadow roots cannot see the attribute, so the look reaches them through private
 * `--_office-look-*` properties declared on the look's scope. Each element reads one with its
 * default-look value as the fallback, so nothing changes outside the look, and the look never
 * redeclares a public token a host may have overridden. A product's light-DOM chrome selects the
 * attribute directly (for PowerPoint, `pptx/render/editor-chrome/cards-css.ts`).
 */
export declare const OFFICE_LOOK_ATTRIBUTE = "data-office-look";
export declare const OFFICE_LOOKS: readonly ['default', 'cards'];
export type OfficeLook = (typeof OFFICE_LOOKS)[number];
/**
 * The private properties the shared elements read under the cards look. Declared again on each
 * theme scope inside the look, so a dark scope nested in a light one gets its own shadows.
 */
export declare const CARDS_LOOK_PROPERTIES: Readonly<Record<string, string>>;
export declare const CARDS_LOOK_CSS: string;
/** The look a value names, `default` for anything else (a missing or unknown attribute). */
export declare function normalizeOfficeLook(value: unknown): OfficeLook;
/**
 * Set a scope's look. The default look removes the attribute, so the scope inherits whatever an
 * outer scope chose. Only the attribute changes: mounted editors keep their state.
 */
export declare function applyOfficeLook(element: Element, look: OfficeLook | undefined): void;
