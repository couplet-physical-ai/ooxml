import { type ForwardRefExoticComponent, type PropsWithoutRef, type ReactElement, type ReactNode, type RefAttributes } from 'react';
import { type DefaultRules, type OfficeDefaults } from './defaults.js';
export interface OfficeDefaultsProviderProps extends OfficeDefaults {
    children?: ReactNode;
}
/**
 * Theme, colours and locale for every Office component below, whatever its product. A nested
 * provider inherits what it leaves out. An explicit prop on a component wins.
 */
export declare function OfficeDefaultsProvider(props: OfficeDefaultsProviderProps): ReactElement;
/** The defaults in effect here; an empty object without a provider. */
export declare function useOfficeDefaults(): OfficeDefaults;
/** `component` taking the provider's value for each prop in `rules` its host leaves undefined. */
export declare function withOfficeDefaults<Props extends object, H>(component: ForwardRefExoticComponent<PropsWithoutRef<Props> & RefAttributes<H>>, rules?: DefaultRules): ForwardRefExoticComponent<PropsWithoutRef<Props> & RefAttributes<H>>;
