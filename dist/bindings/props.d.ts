import type { AnyContract } from './contract.js';
export declare function propKeys(contract: Pick<AnyContract, 'props'>): string[];
/**
 * Copies the contract's props out of a framework's props or component instance. `undefined`
 * values are copied too (meaning "not provided") unless `definedOnly` drops them.
 */
export declare function pickProps<P extends object>(contract: Pick<AnyContract, 'props'>, source: object, definedOnly?: boolean): P;
