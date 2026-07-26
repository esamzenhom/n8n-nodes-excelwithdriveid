"use strict";
Object.defineProperty(exports, "__esModule", { value: true });
exports.getDriveId = getDriveId;
exports.getBaseUri = getBaseUri;
exports.microsoftApiRequest = microsoftApiRequest;
exports.microsoftApiRequestAllItems = microsoftApiRequestAllItems;
exports.microsoftApiRequestAllItemsSkip = microsoftApiRequestAllItemsSkip;
const n8n_workflow_1 = require("n8n-workflow");
async function getDriveId(itemIndex) {
    const driveId = this.getNodeParameter('driveId', itemIndex ?? 0, undefined);
    return driveId;
}
function getBaseUri(credentials, driveId) {
    const baseUrl = (typeof credentials.graphApiBaseUrl === 'string' && credentials.graphApiBaseUrl !== ''
        ? credentials.graphApiBaseUrl
        : 'https://graph.microsoft.com').replace(/\/+$/, '');
    if (driveId) {
        return `${baseUrl}/v1.0/drives/${driveId}`;
    }
    return `${baseUrl}/v1.0/me/drive`;
}
async function microsoftApiRequest(method, resource, body = {}, qs = {}, uri, headers = {}, itemIndex) {
    const credentials = await this.getCredentials('microsoftExcelOAuth2Api');
    const driveId = await getDriveId.call(this, itemIndex);
    const baseUrl = getBaseUri(credentials, driveId);
    const options = {
        headers: {
            'Content-Type': 'application/json',
        },
        method,
        body,
        qs,
        uri: uri || `${baseUrl}${resource}`,
        json: true,
    };
    try {
        if (Object.keys(headers).length !== 0) {
            options.headers = Object.assign({}, options.headers, headers);
        }
        return await this.helpers.requestOAuth2.call(this, 'microsoftExcelOAuth2Api', options);
    }
    catch (error) {
        throw new n8n_workflow_1.NodeApiError(this.getNode(), error);
    }
}
async function microsoftApiRequestAllItems(propertyName, method, endpoint, body = {}, query = {}, itemIndex) {
    const returnData = [];
    let responseData;
    let uri;
    query.$top = 100;
    do {
        responseData = await microsoftApiRequest.call(this, method, endpoint, body, query, uri, {}, itemIndex);
        uri = responseData['@odata.nextLink'];
        if (uri?.includes('$top')) {
            delete query.$top;
        }
        returnData.push.apply(returnData, responseData[propertyName]);
    } while (responseData['@odata.nextLink'] !== undefined);
    return returnData;
}
async function microsoftApiRequestAllItemsSkip(propertyName, method, endpoint, body = {}, query = {}, itemIndex) {
    const returnData = [];
    let responseData;
    query.$top = 100;
    query.$skip = 0;
    do {
        responseData = await microsoftApiRequest.call(this, method, endpoint, body, query, undefined, {}, itemIndex);
        query.$skip += query.$top;
        returnData.push.apply(returnData, responseData[propertyName]);
    } while (responseData.value.length !== 0);
    return returnData;
}
//# sourceMappingURL=index.js.map