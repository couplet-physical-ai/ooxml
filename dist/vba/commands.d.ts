export type VbaProductCommand = 'macros' | 'editor' | 'security';
export declare const VBA_PRODUCT_COMMAND = "office-vba-command";
/** Sends a command from a product's ribbon to its document session. */
export declare function requestVbaCommand(element: EventTarget, command: VbaProductCommand): void;
