/** Internal UI ABI, independent of package versions. Bump for incompatible contracts. */
export declare const CONTRACT_REVISION = 1;
/** Throws when a tag is already defined by an incompatible ooxml-ui build. */
export declare function assertContract(registry: Pick<CustomElementRegistry, 'get'>, tag: string): void;
/**
 * Define `tag` once per registry. Classes are built lazily inside `make`, so importing this
 * package never touches `HTMLElement` (SSR-safe); only a define call needs a DOM.
 */
export declare function defineOnce(registry: CustomElementRegistry, tag: string, make: () => CustomElementConstructor): void;
/**
 * The one way an ooxml-ui class enters a registry: it carries the contract stamp and honours
 * properties a host set before the definition loaded. The caller has checked the tag is free.
 */
export declare function defineElement(registry: CustomElementRegistry, tag: string, ctor: CustomElementConstructor): void;
/** Stamp a constructor with this build's contract revision. */
export declare function markContract(ctor: CustomElementConstructor): void;
export type Definer = ((registry?: CustomElementRegistry) => void) & {
    readonly tag: string;
};
/** The registry of the current window, or undefined where there is no DOM (SSR). */
export declare function browserRegistry(): CustomElementRegistry | undefined;
/**
 * Wrap a per-tag `make` factory into a public, SSR-safe, idempotent definer. `requires` are the
 * elements this one renders inside its own template; defining the composite defines them first, so
 * a product that registers only the element it uses never gets a silently inert inner control.
 */
export declare function definer(tag: string, make: () => CustomElementConstructor, requires?: readonly Definer[]): Definer;
/** Bubbling, composed event: crosses shadow boundaries like the native ones do. */
export declare function emit<T>(host: HTMLElement, type: string, detail: T, cancelable?: boolean): boolean;
/**
 * A boolean property value as its attribute would read it: `''` means present, as in
 * `checked=""`. Frameworks that pass attribute idioms through properties (Svelte's
 * `checked={on ? '' : undefined}`) therefore keep working.
 */
export declare function present(value: unknown): boolean;
