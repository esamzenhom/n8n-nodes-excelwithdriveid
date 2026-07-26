declare module '@utils/utilities' {
	export function updateDisplayOptions(
		displayOptions: { show?: Record<string, string[]>; hide?: Record<string, string[]> },
		properties: any[],
	): any[];

	export function generatePairedItemData(length: number): any[];

	export function processJsonInput(data: any, parameterName: string): any[];

	export function wrapData(data: any): any;
}