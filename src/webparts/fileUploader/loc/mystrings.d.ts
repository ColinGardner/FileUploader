declare interface IFileUploaderWebPartStrings {
	RELEASE_DATE: string;
	VERSION: string;
	WEB_PART_INFO: string;
	DATA_SOURCE: string;
	SELECT_LIBRARY: string;
	LIBRARY: string;
	WEB_PART_TITLE: string;
	DROP_FILES: string;
}

declare module 'FileUploaderWebPartStrings' {
	const strings: IFileUploaderWebPartStrings;
	export = strings;
}
