import { type AnyContract } from './contract.js';
/**
 * Reads the contract's props from a component whose props are all signal inputs (`label =
 * input<string>()`): each field is called. A field that is not a function is read as a plain
 * value, so a component may keep a few `@Input()`s, but never one whose value is a function.
 */
export declare function signalInputs<P extends object>(contract: Pick<AnyContract, 'props'>, component: object): P;
/**
 * Makes the decorator a signal `input()` or `model()` field needs when the component is not
 * compiled by ngtsc (a Vite or esbuild build): without it a JIT-compiled host does not see the
 * field as an input, and `setInput` would replace the signal instead of setting it. Pass Angular's
 * own `Input`, so this module stays free of Angular imports:
 * `const SignalInput = signalInputDecorator(Input);` then `@SignalInput() readonly zoom = input(1);`.
 * `isSignal` is the flag the compiler records; it is not in `Input`'s public type.
 *
 * When ngtsc does compile the class (a host building the source ahead of time), it recognises
 * `input()` itself and strips Angular's decorators but not this one, which TypeScript then applies
 * as a standard decorator `(value, context)`. Angular's `Input` throws in that form, so the
 * decorator does nothing there: the compiled metadata already declares the input.
 */
export declare function signalInputDecorator(input: (options: never) => unknown): () => FieldDecorator;
/**
 * The output counterpart of `signalInputDecorator`: pass Angular's `Output`, then
 * `@SignalOutput() readonly zoomChange = output<number>();` (or `@SignalOutput('readOnlyChange')` on
 * a `model()`). Angular's own `@Output` on an `output()` field is refused by ngtsc (NG1050), and a
 * JIT host without it never sees the output; this alias is invisible to ngtsc and does nothing
 * when applied as a standard decorator.
 */
export declare function signalOutputDecorator(output: (alias?: string) => unknown): (alias?: string) => FieldDecorator;
/**
 * A field decorator that type-checks under both `experimentalDecorators` and standard decorators:
 * with the legacy `PropertyDecorator` type, a host compiling the source with standard decorators
 * gets TS1240 on every field, and ngtsc then leaves the whole component uncompiled.
 */
export type FieldDecorator = (target: unknown, key: unknown) => void;
/**
 * The mount options of a signal-based component: its signal inputs plus handler options that emit
 * its outputs (`documentChange = output<...>()`, and `dirtyChange`, `load`... for the lifecycle
 * slots the contract maps). A modelled event (`readOnly`) sets a `model()` signal, or emits a
 * `readOnlyChange` output, only when the value differs. Call it inside an `effect()` so the
 * signal reads are tracked.
 */
export declare function angularSignalOptions<O extends object>(contract: Pick<AnyContract, 'props' | 'events' | 'lifecycle'>, component: object, extra?: readonly string[], overrides?: Partial<O>): O;
