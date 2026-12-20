/**
 * Properties a host assigned to an element before its definition loaded. Until the upgrade they
 * are plain own properties hiding the class's accessors. The rule, the one the standard custom
 * element pattern and Lit follow: such a value counts as written just after the upgrade, so it
 * wins over the attributes the element had then, and any later write, property or attribute, wins
 * over it.
 *
 * Held values are replayed through the class's setters when the element connects (before its own
 * `connectedCallback` runs, so mount-time options apply to the first build), or after the current
 * script when it was upgraded while detached. Until then each name has an own accessor that reads
 * the class's value and passes writes through; a write that is not part of the upgrade drops the
 * held value for that name.
 */
/**
 * Lifts the early values off `element` so its constructor and attribute callbacks run against the
 * class's defaults, and schedules their replay. Safe to call more than once.
 */
export declare function holdEarlyProperties(element: HTMLElement): void;
/** Gives the held values to the class's setters. A setter that refuses its value is reported. */
export declare function releaseEarlyProperties(element: HTMLElement): void;
/** Wraps the lifecycle callbacks of `ctor`'s elements so early properties follow the rule above. */
export declare function adoptEarlyProperties(ctor: CustomElementConstructor): void;
