import { createDefaultsMerger, resolveDefaults, sharedContext, NO_DEFAULTS } from '../../chunk-KCTSEOOP.js';
import '../../chunk-CACA5GSB.js';
import { useState, useContext, createElement, forwardRef, createContext } from 'react';

var context = () => sharedContext(createContext, () => createContext(NO_DEFAULTS));
function OfficeDefaultsProvider(props) {
  let { theme, themeColors, locale, children } = props, [merge] = useState(createDefaultsMerger), value = merge(useContext(context()), { theme, themeColors, locale });
  return createElement(context().Provider, { value }, children);
}
function useOfficeDefaults() {
  return useContext(context());
}
function withOfficeDefaults(component, rules) {
  let wrapped = forwardRef(function(props, ref) {
    let resolved = resolveDefaults(props, useOfficeDefaults(), rules);
    return createElement(
      component,
      { ...resolved, ref }
    );
  });
  return wrapped.displayName = component.displayName, wrapped;
}

export { OfficeDefaultsProvider, useOfficeDefaults, withOfficeDefaults };
