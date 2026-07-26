import type {
	IDataObject,
	ILoadOptionsFunctions,
	INodeListSearchItems,
	INodeListSearchResult,
} from 'n8n-workflow';

import { microsoftApiRequest, getDriveId } from '../transport';

export async function searchWorkbooks(
	this: ILoadOptionsFunctions,
	filter?: string,
	paginationToken?: string,
): Promise<INodeListSearchResult> {
	const fileExtensions = ['.xlsx', '.xlsm', '.xlst'];
	const extensionFilter = fileExtensions.join(' OR ');

	const q = filter || extensionFilter;

	const driveId = await getDriveId.call(this);

	let response: IDataObject = {};

	if (paginationToken) {
		response = await microsoftApiRequest.call(
			this,
			'GET',
			'',
			undefined,
			undefined,
			paginationToken,
		);
	} else {
		const endpoint = driveId
			? `/drives/${driveId}/root/search(q='${q}')`
			: `/drive/root/search(q='${q}')`;

		response = await microsoftApiRequest.call(
			this,
			'GET',
			endpoint,
			undefined,
			{
				select: 'id,name,webUrl',
				$top: 100,
			},
		);
	}

	if (response.value && filter) {
		response.value = (response.value as IDataObject[]).filter((workbook: IDataObject) => {
			return fileExtensions.some((extension) => (workbook.name as string).includes(extension));
		});
	}

	return {
		results: (response.value as IDataObject[]).map((workbook: IDataObject) => {
			for (const extension of fileExtensions) {
				if ((workbook.name as string).includes(extension)) {
					workbook.name = (workbook.name as string).replace(extension, '');
					break;
				}
			}
			return {
				name: workbook.name as string,
				value: workbook.id as string,
				url: workbook.webUrl as string,
			};
		}),
		paginationToken: response['@odata.nextLink'],
	};
}

export async function getWorksheetsList(
	this: ILoadOptionsFunctions,
): Promise<INodeListSearchResult> {
	const workbookRLC = this.getNodeParameter('workbook') as IDataObject;
	const workbookId = workbookRLC.value as string;
	let workbookURL = (workbookRLC.cachedResultUrl as string) ?? '';

	if (workbookURL.includes('1drv.ms')) {
		workbookURL = `https://onedrive.live.com/edit.aspx?resid=${workbookId}`;
	}

	const driveId = await getDriveId.call(this);

	const endpoint = driveId
		? `/drives/${driveId}/items/${workbookId}/workbook/worksheets`
		: `/drive/items/${workbookId}/workbook/worksheets`;

	let response: IDataObject = {};

	response = await microsoftApiRequest.call(
		this,
		'GET',
		endpoint,
		undefined,
		{
			select: 'id,name',
		},
	);

	return {
		results: (response.value as IDataObject[]).map((worksheet: IDataObject) => ({
			name: worksheet.name as string,
			value: worksheet.id as string,
			url: workbookURL
				? `${workbookURL}&activeCell=${encodeURIComponent(worksheet.name as string)}!A1`
				: undefined,
		})),
	};
}

export async function getWorksheetTables(
	this: ILoadOptionsFunctions,
): Promise<INodeListSearchResult> {
	const workbookRLC = this.getNodeParameter('workbook') as IDataObject;
	const workbookId = workbookRLC.value as string;
	let workbookURL = (workbookRLC.cachedResultUrl as string) ?? '';

	if (workbookURL.includes('1drv.ms')) {
		workbookURL = `https://onedrive.live.com/edit.aspx?resid=${workbookId}`;
	}

	const worksheetId = this.getNodeParameter('worksheet', undefined, {
		extractValue: true,
	}) as string;

	const driveId = await getDriveId.call(this);

	const tablesEndpoint = driveId
		? `/drives/${driveId}/items/${workbookId}/workbook/worksheets/${worksheetId}/tables`
		: `/drive/items/${workbookId}/workbook/worksheets/${worksheetId}/tables`;

	let response: IDataObject = {};

	response = await microsoftApiRequest.call(
		this,
		'GET',
		tablesEndpoint,
		undefined,
	);

	const results: INodeListSearchItems[] = [];

	for (const table of response.value as IDataObject[]) {
		const name = table.name as string;
		const value = table.id as string;

		const rangeEndpoint = driveId
			? `/drives/${driveId}/items/${workbookId}/workbook/worksheets/${worksheetId}/tables/${value}/range`
			: `/drive/items/${workbookId}/workbook/worksheets/${worksheetId}/tables/${value}/range`;

		const { address } = await microsoftApiRequest.call(
			this,
			'GET',
			rangeEndpoint,
			undefined,
			{
				select: 'address',
			},
		);

		const [sheetName, sheetRange] = address.split('!' as string);

		let url;
		if (workbookURL) {
			url = `${workbookURL}&activeCell=${encodeURIComponent(sheetName as string)}${
				sheetRange ? '!' + (sheetRange as string) : ''
			}`;
		}

		results.push({ name, value, url });
	}

	return { results };
}

export async function getDrivesList(
	this: ILoadOptionsFunctions,
): Promise<INodeListSearchResult> {
	const response = await microsoftApiRequest.call(
		this,
		'GET',
		'/drives',
		undefined,
		{
			$top: 100,
		},
	);

	return {
		results: (response.value as IDataObject[]).map((drive: IDataObject) => ({
			name: drive.name as string || (drive.id as string),
			value: drive.id as string,
			description: drive.driveType as string,
		})),
	};
}