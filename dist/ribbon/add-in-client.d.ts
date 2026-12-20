import type { OfficeHostName } from './add-in-protocol.js';
export type OfficeAddInResult<T> = {
    asyncContext: unknown;
} & ({
    status: 'succeeded';
    value: T;
} | {
    status: 'failed';
    error: {
        code: string;
        message: string;
    };
});
type Callback<T> = (result: OfficeAddInResult<T>) => void;
type CallOptions = {
    asyncContext?: unknown;
    coercionType?: string;
};
type Ready = {
    host: OfficeHostName;
    platform: 'OfficeOnline';
};
/** Connect the compatible client from inside the publisher's sandboxed frame. */
export declare function connectOfficeAddIn(parentOrigin: string): {
    onReady: (callback?: (info: Ready) => void) => Promise<Ready>;
    context: {
        readonly host: OfficeHostName | undefined;
        readonly platform: "OfficeOnline" | undefined;
        document: {
            getSelectedDataAsync(coercionType: string, options: CallOptions | null | Callback<string>, callback?: Callback<string>): Promise<void>;
            setSelectedDataAsync(text: string, options: CallOptions | null | Callback<undefined>, callback?: Callback<undefined>): Promise<void>;
        };
        requirements: {
            isSetSupported: (name: string, minVersion?: string) => boolean;
        };
    };
    CoercionType: {
        Text: string;
    };
    AsyncResultStatus: {
        Succeeded: string;
        Failed: string;
    };
    HostType: {
        Word: string;
        Excel: string;
        PowerPoint: string;
    };
    PlatformType: {
        OfficeOnline: string;
    };
};
export {};
