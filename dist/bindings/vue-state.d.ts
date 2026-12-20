import { type Ref, type ShallowRef } from 'vue';
/**
 * Composable: the element's state through a template ref to a binding component, as a readonly
 * `shallowRef` that is `null` before mount and after unmount and follows ref replacement.
 * Products re-export it typed: `useWordState = (ref) => useBindingState<WordState>(ref)`.
 */
export declare function useBindingState<S>(target: Ref<unknown>): Readonly<ShallowRef<S | null>>;
