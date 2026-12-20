import { type OfficeDefaults } from './defaults.js';
/** Defaults, or a function (a signal, a getter over `$state`) read again whenever it changes. */
export type DefaultsSource = OfficeDefaults | (() => OfficeDefaults);
/** The parts of `@angular/core` that `angularDefaults` uses. */
export interface AngularDefaultsCore {
    InjectionToken: new (description: string) => any;
    inject(token: any, options?: any): any;
    computed<T>(read: () => T): () => T;
}
/** An Angular `FactoryProvider`. */
export interface OfficeDefaultsFactoryProvider {
    provide: any;
    useFactory: () => () => OfficeDefaults;
}
export interface AngularDefaults {
    /** For `bootstrapApplication`, a route or a component's `providers`. Nested ones merge. */
    provideOfficeDefaults(source: DefaultsSource): OfficeDefaultsFactoryProvider;
    /** The defaults here as a signal; empty without a provider. Needs an injection context. */
    injectOfficeDefaults(): () => OfficeDefaults;
}
/** `angularDefaults({ InjectionToken, inject, computed })`: every product gets the same token. */
export declare function angularDefaults(angular: AngularDefaultsCore): AngularDefaults;
/** Svelte's `getContext` and `setContext`. */
export interface SvelteContexts {
    getContext<T>(key: unknown): T;
    setContext<T>(key: unknown, value: T): T;
}
export interface SvelteDefaults {
    /** Call while a component initialises; pass a getter to follow `$state` and props. */
    setOfficeDefaults(source: DefaultsSource): void;
    /** A getter for the defaults here: read it in markup, `$derived` or an effect. */
    getOfficeDefaults(): () => OfficeDefaults;
}
/** `svelteDefaults({ getContext, setContext })`. */
export declare function svelteDefaults({ getContext, setContext }: SvelteContexts): SvelteDefaults;
