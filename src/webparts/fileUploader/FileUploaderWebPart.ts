import * as React from 'react';
import * as ReactDom from 'react-dom';
import { Version } from '@microsoft/sp-core-library';
import { type IPropertyPaneConfiguration, IPropertyPaneField, IPropertyPaneGroup, PropertyPaneLabel, PropertyPaneTextField } from '@microsoft/sp-property-pane';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';
import { IReadonlyTheme } from '@microsoft/sp-component-base';
import * as strings from 'FileUploaderWebPartStrings';
import * as packageSolution from '../../../config/package-solution.json';
import FileUploader, { IFileUploaderProps } from './components/FileUploader';
import { IFieldInfo, ISiteUserInfo, IWebInfo, SPFI, SPFx, spfi  } from '@pnp/sp/presets/all';
import { ContextInfo, EnvironmentInfo, PropertiesInfo } from './common/ConfigClasses';
import { PropertyFieldListPicker, PropertyFieldListPickerOrderBy } from '@pnp/spfx-property-controls';

export interface IFileUploaderWebPartProps {
    webPartTitle: string;                         // The web part title text.
	libraryId: string | string[];                 // The unique ID of the library (in our case the value will be a string as we are only selecting one library).   
}

export default class FileUploaderWebPart extends BaseClientSideWebPart<IFileUploaderWebPartProps> {

	private _theme: IReadonlyTheme | undefined;                         // The UI colour theme of the site.
    private _sp: SPFI = null;                                           // The hook into the PnP JS object model for the site in which the web part is hosted.
    private _webInfo: IWebInfo = null;                                  // Provides information on the hosting web site.
    private _listFields: IFieldInfo[] = null;                           // Will store the collection of fields (columns) defined on the selected document library.
    private _currentUser: ISiteUserInfo = null;                         // Provide access to the current user so we can determine their permissions.

	// Accessor method to return the unique ID of the selected library.  
    // The library picker controls can be configured for multi-select and so might return an array of string values.  However, we only need a single library 
    // and so we just return the first value in the array if the control returns an array values, otherwise a simple string value. If no library is currently selected, 
    // an empty string is returned.
    private get libraryId(): string{
        if (this.properties.libraryId) {
            return Array.isArray(this.properties.libraryId) ? this.properties.libraryId[0] : this.properties.libraryId;
        }
        else {
            return "";
        }
    }
   

	// The theme is passed to subordinate React components so that the UI can adopt the styles and attributes of the site's branding.
    protected onThemeChanged(currentTheme: IReadonlyTheme | undefined): void {
        this._theme = currentTheme;
    }

	// Forces a re-render of the web part if the user changes the browser window size.
    protected onAfterResize(newWidth: number): void {
        this.render();  
    }

	// Returns true if the current users is a site collection admin.  
    // This is used to determine whether to enable the page layout config button in the web part property pane as we only want this capability to be available to site admins.
    private get isSiteAdmin(): boolean {
        return this._currentUser ? this._currentUser.IsSiteAdmin : false;
    }

    // Accessor methods for the web part title
    private get webPartTitle(): string {
        return this.properties.webPartTitle;
    }

    private set webPartTitle(value: string) {
        this.properties.webPartTitle = value;
    }

	// This property is the collection Web part property values passed to the main React component.  
    // Instead of passing individual web part properties, all the properties are defined in a custom PropertiesInfo class.  
    // This means that a single object paramater needs to be passed to the React component, rather than the many separate properties.
    private get propertiesInfo(): PropertiesInfo {
        return new PropertiesInfo(this.webPartTitle, this.libraryId, this._listFields);
    }

	// Context Information passed to the React component.  This is environmental information that will not change for this each web part instance.
    private get contextInfo(): ContextInfo {
        return new ContextInfo(this.context, this._sp, this._webInfo);
    }

	// Dynamic environment information passed to the main React component.  This is environmental information that could change, such as when the user resizes 
    // their browser or switches between page edit and view mode, or changes the layout of the page or even the colour theme of the site.
    private get environmentInfo(): EnvironmentInfo {
        return new EnvironmentInfo(this._theme, this.width, this.displayMode);
    }

	public render(): void {
		const element: React.ReactElement<IFileUploaderProps> = React.createElement(
			FileUploader,
			{
				contextInfo : this.contextInfo,
				propertiesInfo: this.propertiesInfo,
				environmentInfo: this.environmentInfo,
				updateWebPartTitle: (value: string) => {    
					this.webPartTitle = value;       
				}
			}
		);

		ReactDom.render(element, this.domElement);
	}

	protected async onInit(): Promise<void> {
		await super.onInit();
        this._sp = spfi().using(SPFx(this.context));
        this._webInfo = await this._sp.web();
        this._currentUser = await this._sp.web.currentUser();
        this._listFields = this.libraryId ? await this.contextInfo.sp.web.lists.getById(this.libraryId).fields() : null;
	}


	protected onDispose(): void {
		ReactDom.unmountComponentAtNode(this.domElement);
	}

	protected get dataVersion(): Version {
		return Version.parse('1.0');
	}

	// This returns the version number as specified in the package-solution.json file.  
    // For this to work we need to add the typings.d.ts file to the src folder in the solution directory
    private get versionNumber(): string {
        return (<any>packageSolution).solution.version;
    }

	// Returns a version information string, to be displayed in the 2nd page of the web part properties, to display the solution version number.
    private get versionString(): string {
        return `${strings.VERSION}: ${this.versionNumber}`;
    }

    // This returns the release date as specified in the package-solution.json file.  Note that the release date attribute does not exist by default, 
    // we needed to add it to the package-solution.json as an attribute in the metadata section.  As above, for this to work we need to add the 
    // typings.d.ts file to the src folder in the solution directory.
    private get releaseDate(): string {
        return (<any>packageSolution).solution.metadata.releaseDate;
    }

	// Returns text info string to be displayed in the 2nd page of the web part properties to show the solution release date value.
    private get releaseDateString(): string {
        return `${strings.RELEASE_DATE}: ${this.releaseDate}`;
    }

	// Returns the property pane controls for the data source group.
    private get dataSourceGroup(): IPropertyPaneGroup {
        const fieldControls: Array<IPropertyPaneField<any>> = new Array<IPropertyPaneField<any>>();
        
        //Library Picker
        const libraryPicker = PropertyFieldListPicker('libraryId', {
            label: strings.SELECT_LIBRARY,
            selectedList: this.properties.libraryId,
            includeHidden: false,
            orderBy: PropertyFieldListPickerOrderBy.Title,
            disabled: false,
            onPropertyChange: this.onPropertyPaneFieldChanged.bind(this),
            properties: this.properties,
            context: this.context as any,
            onGetErrorMessage: null,
            deferredValidationTime: 0,
            baseTemplate: 101,
            key: 'listPickerFieldId'
        });

		fieldControls.push(libraryPicker);

        return {
            isCollapsed: false,		
            groupName: strings.DATA_SOURCE,
            groupFields: fieldControls
        }
    }

	//The array of property pane groups for the 1st page in the web part property pane
    private get propertyGroups(): IPropertyPaneGroup[] {
        const groups: Array<IPropertyPaneGroup> = new Array<IPropertyPaneGroup>();
        groups.push(this.dataSourceGroup);        
        return groups;
    }

	protected getPropertyPaneConfiguration(): IPropertyPaneConfiguration {
		return {
			pages: [
						{
							header: { description: ""},
							groups: this.propertyGroups
						},
						{	
							header: {description: strings.WEB_PART_INFO	},
							groups: [
								{
									groupName: "",
									groupFields: [
										PropertyPaneLabel("", {	text: this.versionString }),
										PropertyPaneLabel("", { text: this.releaseDateString })
									]
								}
							]
						}
					]
			}
	}
}
