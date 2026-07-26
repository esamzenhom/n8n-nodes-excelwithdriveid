import type { IDataObject, IExecuteFunctions, IHttpRequestMethods, ILoadOptionsFunctions } from 'n8n-workflow';
export declare function getDriveId(this: IExecuteFunctions | ILoadOptionsFunctions, itemIndex?: number): Promise<string | undefined>;
export declare function getBaseUri(credentials: {
    graphApiBaseUrl?: string;
}, driveId?: string): string;
export declare function microsoftApiRequest(this: IExecuteFunctions | ILoadOptionsFunctions, method: IHttpRequestMethods, resource: string, body?: any, qs?: IDataObject, uri?: string, headers?: IDataObject, itemIndex?: number): Promise<any>;
export declare function microsoftApiRequestAllItems(this: IExecuteFunctions | ILoadOptionsFunctions, propertyName: string, method: IHttpRequestMethods, endpoint: string, body?: any, query?: IDataObject, itemIndex?: number): Promise<any>;
export declare function microsoftApiRequestAllItemsSkip(this: IExecuteFunctions | ILoadOptionsFunctions, propertyName: string, method: IHttpRequestMethods, endpoint: string, body?: any, query?: IDataObject, itemIndex?: number): Promise<any>;
//# sourceMappingURL=index.d.ts.map