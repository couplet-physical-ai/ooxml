/** Preflight every tag before installing styles or defining any new controls. */
export declare function assertWebControlContract(registry: Pick<CustomElementRegistry, 'get'>, names: readonly string[]): void;
/** Only stamp implementations defined by this bundle, never unmarked legacy tags. */
export declare function markWebControlContract(ctor: CustomElementConstructor): void;
//# sourceMappingURL=registration-contract.d.ts.map