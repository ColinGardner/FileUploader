declare interface IFileUploaderWebPartStrings {
	RELEASE_DATE: string;
	VERSION: string;
	WEB_PART_INFO: string;
	DATA_SOURCE: string;
	SELECT_LIBRARY: string;
	LIBRARY: string;
	WEB_PART_TITLE: string;
	DROP_FILES: string;
	NOT_PDF_MSG: string;
	SAVE: string;
	CLOSE: string;
	CANCEL: string;
	SET_DOCUMENT_PROPERTIES: string;
	AN_ERROR_HAS_OCCURRED: string;
	ERROR_OCCURRED_REVIEW_CONSOLE_MSG: string;
	SELECT_A_DATE: string;
	FILE_UPLOADED: string;
	FILE_UPLOADED_MESSAGE: string;
}

declare module 'FileUploaderWebPartStrings' {
	const strings: IFileUploaderWebPartStrings;
	export = strings;
}
