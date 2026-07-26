"use strict";
Object.defineProperty(exports, "__esModule", { value: true });
exports.searchWorkbooks = searchWorkbooks;
exports.getWorksheetsList = getWorksheetsList;
exports.getWorksheetTables = getWorksheetTables;
exports.getDrivesList = getDrivesList;
const transport_1 = require("../transport");
async function searchWorkbooks(filter, paginationToken) {
    const fileExtensions = ['.xlsx', '.xlsm', '.xlst'];
    const extensionFilter = fileExtensions.join(' OR ');
    const q = filter || extensionFilter;
    const driveId = await transport_1.getDriveId.call(this);
    let response = {};
    if (paginationToken) {
        response = await transport_1.microsoftApiRequest.call(this, 'GET', '', undefined, undefined, paginationToken);
    }
    else {
        const endpoint = driveId
            ? `/drives/${driveId}/root/search(q='${q}')`
            : `/drive/root/search(q='${q}')`;
        response = await transport_1.microsoftApiRequest.call(this, 'GET', endpoint, undefined, {
            select: 'id,name,webUrl',
            $top: 100,
        });
    }
    if (response.value && filter) {
        response.value = response.value.filter((workbook) => {
            return fileExtensions.some((extension) => workbook.name.includes(extension));
        });
    }
    return {
        results: response.value.map((workbook) => {
            for (const extension of fileExtensions) {
                if (workbook.name.includes(extension)) {
                    workbook.name = workbook.name.replace(extension, '');
                    break;
                }
            }
            return {
                name: workbook.name,
                value: workbook.id,
                url: workbook.webUrl,
            };
        }),
        paginationToken: response['@odata.nextLink'],
    };
}
async function getWorksheetsList() {
    const workbookRLC = this.getNodeParameter('workbook');
    const workbookId = workbookRLC.value;
    let workbookURL = workbookRLC.cachedResultUrl ?? '';
    if (workbookURL.includes('1drv.ms')) {
        workbookURL = `https://onedrive.live.com/edit.aspx?resid=${workbookId}`;
    }
    const driveId = await transport_1.getDriveId.call(this);
    const endpoint = driveId
        ? `/drives/${driveId}/items/${workbookId}/workbook/worksheets`
        : `/drive/items/${workbookId}/workbook/worksheets`;
    let response = {};
    response = await transport_1.microsoftApiRequest.call(this, 'GET', endpoint, undefined, {
        select: 'id,name',
    });
    return {
        results: response.value.map((worksheet) => ({
            name: worksheet.name,
            value: worksheet.id,
            url: workbookURL
                ? `${workbookURL}&activeCell=${encodeURIComponent(worksheet.name)}!A1`
                : undefined,
        })),
    };
}
async function getWorksheetTables() {
    const workbookRLC = this.getNodeParameter('workbook');
    const workbookId = workbookRLC.value;
    let workbookURL = workbookRLC.cachedResultUrl ?? '';
    if (workbookURL.includes('1drv.ms')) {
        workbookURL = `https://onedrive.live.com/edit.aspx?resid=${workbookId}`;
    }
    const worksheetId = this.getNodeParameter('worksheet', undefined, {
        extractValue: true,
    });
    const driveId = await transport_1.getDriveId.call(this);
    const tablesEndpoint = driveId
        ? `/drives/${driveId}/items/${workbookId}/workbook/worksheets/${worksheetId}/tables`
        : `/drive/items/${workbookId}/workbook/worksheets/${worksheetId}/tables`;
    let response = {};
    response = await transport_1.microsoftApiRequest.call(this, 'GET', tablesEndpoint, undefined);
    const results = [];
    for (const table of response.value) {
        const name = table.name;
        const value = table.id;
        const rangeEndpoint = driveId
            ? `/drives/${driveId}/items/${workbookId}/workbook/worksheets/${worksheetId}/tables/${value}/range`
            : `/drive/items/${workbookId}/workbook/worksheets/${worksheetId}/tables/${value}/range`;
        const { address } = await transport_1.microsoftApiRequest.call(this, 'GET', rangeEndpoint, undefined, {
            select: 'address',
        });
        const [sheetName, sheetRange] = address.split('!');
        let url;
        if (workbookURL) {
            url = `${workbookURL}&activeCell=${encodeURIComponent(sheetName)}${sheetRange ? '!' + sheetRange : ''}`;
        }
        results.push({ name, value, url });
    }
    return { results };
}
async function getDrivesList() {
    const response = await transport_1.microsoftApiRequest.call(this, 'GET', '/drives', undefined, {
        $top: 100,
    });
    return {
        results: response.value.map((drive) => ({
            name: drive.name || drive.id,
            value: drive.id,
            description: drive.driveType,
        })),
    };
}
//# sourceMappingURL=listSearch.js.map