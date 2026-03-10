import * as React from 'react';
import { ContextInfo, EnvironmentInfo, ProcessingOutcome, PropertiesInfo } from '../common/ConfigClasses';
import { ActionButton, Icon, MessageBar, MessageBarType, TextField } from '@fluentui/react';
import strings from 'FileUploaderWebPartStrings';
import { DisplayMode } from '@microsoft/sp-core-library';
import { DragDropFiles } from "@pnp/spfx-controls-react/lib/DragDropFiles";
import { GeneralUtilities } from '../common/GeneralUtilities';
import { PropertiesDialog } from './PropertiesDialog';
import { FieldTypes, IFieldInfo } from '@pnp/sp/presets/all';


export interface IFileUploaderProps {
	contextInfo: ContextInfo;                     	// Context information.
	propertiesInfo: PropertiesInfo;               	// Configuration properties set in the web part.
	environmentInfo: EnvironmentInfo;             	// Environmental settings.
	updateWebPartTitle: (value: string) => void;  	// Sets the title property of the web part in the parent web part class.
}

export interface IFileUploaderState {
	file: File;
	outcome: ProcessingOutcome;
}

export default class FileUploader extends React.Component<IFileUploaderProps, IFileUploaderState> {

	private fileInputRef = React.createRef<HTMLInputElement>();

	// Class Constructor: Just initialises state properties.
	public constructor(props: any) {
		super(props);    
		this.state = { file: null, outcome: null};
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

	private get outcome(): ProcessingOutcome {
		return this.state.outcome;
	}

	private set outcome(value: ProcessingOutcome) {
		this.setState({outcome: value})
	}

	private get file(): File {
		return this.state.file;
	}

	private set file(value: File) {
		this.setState({file: value});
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
					onChange={(event: React.ChangeEvent<HTMLInputElement>) => {  
						this.file = event.target.files?.[0] || null;														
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
						const input = this.fileInputRef.current;
						input.value = "";
						input.click();
					}}
				>
					{strings.DROP_FILES}
				</ActionButton>
	}


	private get hasFile(): boolean {
		if (this.file) {
			
			return true;
		}
		else {
			return false;
		}
	}


	private get isPdf(): boolean {
		if (this.file) {
			return GeneralUtilities.IsPDF(this.file.name);
		}
		else {
			return false;
		}
	}

	private get notPdfWarningMessageBar(): JSX.Element {
		if (this.hasFile && !this.isPdf) {
			return 	<MessageBar 
						messageBarType={MessageBarType.warning}
						onDismiss={() => {
							this.file = null;
						}}
					>
						{strings.NOT_PDF_MSG}
					</MessageBar>
		}
		else {
			return null;
		}
	}

	private get outcomeMessageBar(): JSX.Element {
		if (this.outcome) {
			return 	<MessageBar 
						messageBarType={this.outcome.messageType}
						onDismiss={() => {
							this.setState({outcome: null, file: null})
						}}
					>
						{this.outcome.msg}
					</MessageBar>
		}
		else {
			return null;
		}
	}

	private get listFields(): IFieldInfo[] {
		return this.propertiesInfo.listFields;
	}

	private get fields(): IFieldInfo[] {
		const fields: Array<IFieldInfo> = new Array<IFieldInfo>();

		const titleFld: IFieldInfo = this.listFields.find(f => f.InternalName === "Title");
		fields.push(titleFld);
		
		const dateFld: IFieldInfo = this.listFields.find(f => f.FieldTypeKind === FieldTypes.DateTime && !f.ReadOnlyField)
		if (dateFld) {
			fields.push(dateFld);
		}

		const mmsField: IFieldInfo = this.listFields.find(f => GeneralUtilities.IsMMSFieldSingle(f));
		if (mmsField) {
			fields.push(mmsField);
		}

		return fields;
	}

	private get propertiesDialog(): JSX.Element {
		if (this.hasFile && this.isPdf) {
			return 	<PropertiesDialog
						file={this.file}
						contextInfo={this.contextInfo}
						libraryId={this.propertiesInfo.libraryId}
						listFields={this.fields}
						onClose={() => {
							this.file = null;
						}}
						onOutcome={(outcome: ProcessingOutcome) => {
							this.setState({outcome: outcome, file: null});
							if (outcome.success) {
								setTimeout(() => {
									this.outcome = null;
								}, 3000)
							}							
						}}
					/>;
		}
		else {
			return null;
		}
	}
	

	private get dragDropContainer(): JSX.Element {
		return 	<div style={{width: this.environmentInfo.webPartWidth}}>
					{this.notPdfWarningMessageBar}
					{this.outcomeMessageBar}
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
								this.file = files;
							}
							else if (this.file) {
								this.file = null;
							}
						}}
				>
							{this.dragDropContainer}
				</DragDropFiles>;
	}

	private get childControls(): JSX.Element {
		return 	<>
					{this.titleTextControl}
					{this.fileUploadControl}
					{this.fileUploadControlInput}
					{this.propertiesDialog}
				</>;
	}

	public render(): React.ReactElement<IFileUploaderProps> {
		return this.childControls;
	}
}
