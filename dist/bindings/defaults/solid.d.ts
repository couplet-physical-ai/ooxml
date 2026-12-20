import { type Accessor, type JSX } from 'solid-js';
import { type DefaultRules, type OfficeDefaults } from './defaults.js';
export interface OfficeDefaultsProviderProps extends OfficeDefaults {
    children?: JSX.Element;
}
/**
 * Theme, colours and locale for every Office component below, whatever its product. A nested
 * provider inherits what it leaves out. An explicit prop on a component wins.
 */
export declare function OfficeDefaultsProvider(props: OfficeDefaultsProviderProps): JSX.Element;
/** The defaults in effect here, as an accessor; an empty object without a provider. */
export declare function useOfficeDefaults(): Accessor<OfficeDefaults>;
/** `component` taking the provider's value for each prop in `rules` its host leaves undefined. */
export declare function withOfficeDefaults<Props extends object, R>(component: (props: Props) => R, rules?: DefaultRules): (props: Props) => R;
