import * as React from 'react';
import { ContextInfo, EnvironmentInfo, PropertiesInfo } from '../common/ConfigClasses';
import { ActionButton, Icon, TextField } from '@fluentui/react';
import strings from 'FileUploaderWebPartStrings';
import { DisplayMode } from '@microsoft/sp-core-library';
import { DragDropFiles } from "@pnp/spfx-controls-react/lib/DragDropFiles";


export interface IFileUploaderProps {
	contextInfo: ContextInfo;                     	// Context information.
	propertiesInfo: PropertiesInfo;               	// Configuration properties set in the web part.
	environmentInfo: EnvironmentInfo;             	// Environmental settings.
	updateWebPartTitle: (value: string) => void;  	// Sets the title property of the web part in the parent web part class.
}

export interface IFileUploaderState {
	files: any;
}

export default class FileUploader extends React.Component<IFileUploaderProps, IFileUploaderState> {

	private fileInputRef = React.createRef<HTMLInputElement>();

	// Class Constructor: Just initialises state properties.
	public constructor(props: any) {
		super(props);    
		this.state = { files: null};
	}

	// Provides shortcut access to the ContextInfo object.
	private get contextInfo(): ContextInfo {
		return this.props.contextInfo;
	}

	// Provides shortcut access to the EnvironmentInfo object.
	private get environmentInfo(): EnvironmentInfo {
		return this.props.environmentInfo;
	}

	// Provides shortcut access to the PropertiesInfo object.
	private get propertiesInfo(): PropertiesInfo {
		return this.props.propertiesInfo;
	}

	// Returns a text value for the web part title. 
	private get webPartTitleText(): string {
		return this.propertiesInfo.webPartTitle;
	}

	// Provides shortcut access to the libraryId value.
	private get libraryId(): string {
		return this.propertiesInfo.libraryId;
	}

	private get files(): any {
		return this.state.files;
	}

	private set files(value: any) {
		this.setState({files: value});
	}

	// Returns the web part title control for use when in normal page-view mode, as a simple <div> element with appropriately styled text.
	private get webPartTitleTextControl(): JSX.Element {
		return <div style={{ fontSize: 20, fontWeight: 600, paddingBottom: 12 }}>{this.webPartTitleText}</div>;
	}

	// Returns the control to display the web part title, when in page-edit mode. The TextField allows the web part title text to be updated and then 
	// calls the updateWebPartTitle() method of the parent base web part class so that the value is persisted in the web part property.
	private get webPartTitleTextField(): JSX.Element {
		return 	<TextField defaultValue={this.webPartTitleText}                      
							styles={{ field: {fontSize: 20, fontWeight: 600}}}
							borderless={true}
							placeholder={strings.WEB_PART_TITLE}
							onChange={(event: any, newValue?: string) => {
								this.props.updateWebPartTitle(newValue);
							}}
				/>;
	}

	// This returns the appropriate web part title control depending on whether the page is currently in edit or read mode.
	// If in page view mode, and no text value has been assigned to the web part title property, null is returned and so no control is displayed.
	private get titleTextControl(): JSX.Element {
		if (this.environmentInfo.displayMode === DisplayMode.Edit) {
			return this.webPartTitleTextField;
		}
		else if (this.webPartTitleText) {
			return this.webPartTitleTextControl;
		}
		else {
			return null;
		}
	}

	private get fileUploadControlInput(): JSX.Element {
        return  <input
					ref={this.fileInputRef}
					type="file"
					style={{ display: 'none' }}
					multiple
					onChange={(event: React.ChangeEvent<HTMLInputElement>) => {                       
						if (event.target.files && event.target.files.length > 0) {
							this.files = event.target.files;
						}
						else if (this.files) {
							this.files = null;
						}
							//console.log(event.target.files);

						//     this.props.processingMsg(strings.UPLOADING_PLEASE_WAIT)
						//     DataUtilities.UploadDocuments(this.contextInfo, this.docSet, this.folder, event.target.files).then(_ => {
						//         this.initialise().catch((reason: any) => {
						//             console.log(reason);
						//         });
						//         this.props.processingMsg("");
						//     }).catch((reason: any) => {
						//         console.log(reason);
						//         this.props.processingMsg("");
						//     }) 
						// }
						
					}}
				/>                       
    }

	private get pdfIcon(): JSX.Element {
		return 	<Icon 
					iconName="Pdf" 
					styles={{ root: {fontSize: 40}}}
				/>;
	}

	private get uploadButton(): JSX.Element {
		return 	<ActionButton
					styles={{root: {fontSize: 20}, icon: {fontSize: 20}}}
					iconProps={{iconName: "CloudUpload"}}
					onClick={() => {
						this.fileInputRef.current.click();
					}}
				>
					{strings.DROP_FILES}
				</ActionButton>
	}
	

	private get dragDropContainer(): JSX.Element {
		return 	<div style={{width: this.environmentInfo.webPartWidth}}>
					<div style={{padding: 12,  border: `dashed 2px ${this.environmentInfo.theme.palette.themePrimary}`, height: 150}}>
						<table cellPadding={0} cellSpacing={0} style={{width: "100%"}}>
							<tr>
								<td style={{textAlign: "center", paddingTop: 12, paddingBottom: 24}}>
									{this.pdfIcon}
								</td>								
							</tr>
							<tr>
								<td style={{textAlign: "center", paddingTop: 12}}>
									{this.uploadButton}
								</td>
							</tr>
						</table>
					</div>
					
				</div>
	}

	private get fileUploadControl(): JSX.Element {
		return 	<DragDropFiles 
						dropEffect="copy" 
						enable={true}  
						onDrop={(files: any) => {
							if (files && files.length > 0) {
								this.files = files;
							}
							else if (this.files) {
								this.files = null;
							}
						}}
				>
							{this.dragDropContainer}
				</DragDropFiles>
	}

	private get childControls(): JSX.Element {
		return 	<>
					{this.titleTextControl}
					{this.fileUploadControl}
					{this.fileUploadControlInput}
				</>;
	}

	public render(): React.ReactElement<IFileUploaderProps> {
		return this.childControls;
	}
}
