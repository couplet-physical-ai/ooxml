import { LitElement, type CSSResult, type PropertyDeclaration, type PropertyDeclarations } from 'lit';
/**
 * Give every bare `var(--office-x)` in a stylesheet the token's default, so a control renders
 * correctly with or without the installed theme (the same fallback `tok()` writes). Sheets stay
 * plain CSS; unknown names and private `--_x` helpers are left alone.
 */
export declare function withTokens(css: string): string;
/** An element's style list: the shared control basics plus its own `.css` files. */
export declare const controlStyles: (...sheets: string[]) => CSSResult[];
/**
 * A boolean attribute that reflects. A property value of `''` counts as present (`checked=""`),
 * so frameworks that pass attribute idioms through properties keep working.
 */
export declare const flag: {
    type: BooleanConstructor;
    reflect: true;
    converter: {
        fromAttribute: (value: string | null) => boolean;
        toAttribute: (value: unknown) => string | null;
    };
};
/** A boolean attribute that is read but never written back (`icon-only`, `caret`). */
export declare const readFlag: {
    type: BooleanConstructor;
    converter: {
        fromAttribute: (value: string | null) => boolean;
    };
};
/** `pressed="true|false"` as a tri-state: absent is `undefined`, `""` and anything but `false` is true. */
export declare const triState: {
    reflect: true;
    converter: {
        fromAttribute: (value: string | null) => boolean | undefined;
        toAttribute: (value: unknown) => string | null;
    };
};
/** A `value` that reads `'on'` while its attribute is absent, like a native checkbox or radio. */
export declare const valueOn: {
    type: StringConstructor;
    converter: {
        fromAttribute: (value: string | null) => string;
    };
};
export type OfficeProperties = PropertyDeclarations;
/**
 * Base class of the ooxml-ui elements. Products subclass these elements (they register an alias
 * tag that keeps their own names), and the earlier hand-built elements always had their shadow DOM
 * the moment the constructor returned. So, unlike a plain Lit element:
 *
 * - The shadow root exists as soon as the constructor returns, so a subclass can attach its own
 *   styles there.
 * - Reading `shadowRoot` of an element that has not rendered yet renders it first (host writes
 *   are held back until it connects and the element re-renders), so a subclass or a host that inspects the shadow DOM right
 *   after construction, or before connecting, finds it. A
 *   microtask renders a connected element that nothing else rendered, for a subclass that
 *   overrides `connectedCallback` without calling `super`.
 * - Updates are synchronous: setting a property or attribute has redrawn the shadow DOM before
 *   the call returns, whether or not the element is connected, the contract every consumer and
 *   test already relies on. An element that prefers Lit's batched updates sets
 *   `static syncUpdates = false`.
 *
 * A constructor must not assign a property a subclass may override with its own accessor (that
 * would run the subclass's setter before its fields exist); elements keep such state in a private
 * field behind a hand-written accessor instead.
 */
export declare class OfficeElement extends LitElement {
    static syncUpdates: boolean;
    private _rendering?;
    private _ready?;
    constructor();
    /**
     * Render now if the element has never rendered; a no-op afterwards or while rendering. A
     * disconnected element may be rendered here from inside a constructor (a subclass reading
     * `shadowRoot`), and a constructor may not add host attributes, so while it renders its host
     * writes are queued and applied before the next write or update, or on connection.
     */
    ensureRendered(): void;
    private _detachedRender?;
    /** True while a detached first render runs (inside a constructor, maybe): no children may be added. */
    protected get detachedFirstRender(): boolean;
    private _queue;
    private _deferring?;
    /** Write to the host element: queued (and dropped) during a detached first render, else applied at once. */
    protected hostWrite(write: () => void): void;
    /**
     * Forget the host writes a detached first render queued. They are stale by the time anything
     * else happens (replaying one would fire an attribute change that overwrites a newer property),
     * and the render that follows connecting recomputes every host write from the current state.
     */
    protected flushHost(): void;
    setAttribute(name: string, value: string): void;
    removeAttribute(name: string): void;
    toggleAttribute(name: string, force?: boolean): boolean;
    /**
     * Reflecting properties write their attribute as soon as they are set, even before the element
     * connects (Lit alone reflects during an update). A `flag` property also stores a real
     * boolean whatever it is given, so a framework writing `''` (the attribute idiom for
     * "present") reads back `true`.
     */
    static createProperty(name: PropertyKey, options?: PropertyDeclaration): void;
    /**
     * Attributes the element reads straight from the DOM, without a property of the same name: a
     * product subclass reads them too, and a framework that assigns properties it finds (React 19)
     * must write the attribute instead. Changing one redraws the element.
     */
    static watched: readonly string[];
    static get observedAttributes(): string[];
    private fromAttribute;
    attributeChangedCallback(name: string, old: string | null, value: string | null): void;
    /** Write a property's value to its attribute now, unless the attribute is where it came from. */
    protected reflectAttribute(attribute: string, value: unknown, options: PropertyDeclaration): void;
    /** Dispatch a bubbling, composed event with `detail`. */
    protected fire<T>(type: string, detail: T, cancelable?: boolean): boolean;
    private get immediate();
    connectedCallback(): void;
    protected performUpdate(): void | Promise<unknown>;
    requestUpdate(name?: PropertyKey, oldValue?: unknown, options?: PropertyDeclaration): void;
}
