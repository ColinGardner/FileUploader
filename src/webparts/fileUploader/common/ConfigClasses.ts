
import { WebPartContext } from "@microsoft/sp-webpart-base";
import { DisplayMode } from "@microsoft/sp-core-library";
import { IReadonlyTheme } from '@microsoft/sp-component-base';
import { IFieldInfo, IWebInfo, SPFI } from "@pnp/sp/presets/all";

/** Description:  This file provides class definitions for the property parameters passed from the main web part class to the main React component.
 *  ------------------------------------------------------------------------------
 *  Developer:    Colin Gardner
 *  Date:         March 2026
 *  ------------------------------------------------------------------------------
 */

// Provides key environmental information that is constant and will not change for each web part instance.
export class ContextInfo {

    public webPartContext: WebPartContext;  // Provided by the base web part class.    
    public sp: SPFI;                        // The SPFx context used by the PnP library to be the entry point to access all artefacts and data in the site.
    public webInfo: IWebInfo;               // Provides access to information on the hosting SharePoint site.


    // Class constructor.
    public constructor(webPartContext: WebPartContext, sp: SPFI, webInfo: IWebInfo) {
        this.webPartContext = webPartContext;          
        this.sp = sp;
        this.webInfo = webInfo;
    }
}

export class PropertiesInfo {    
    public webPartTitle: string;                        //  Title text for the web part.
    public libraryId: string;                           //  The unique ID of the selected library.    
    public listFields: IFieldInfo[];                    //  Contains all field objects that exist on the list/library.   
    
    //Class constructor
    public constructor(webPartTitle: string, libraryId: string, listFields: IFieldInfo[]) {
        this.webPartTitle = webPartTitle;       
        this.libraryId = libraryId;      
        this.listFields = listFields;       
    }
}

// Provides key environmental information which might change as a result of user interaction with the hosting environment at run time.
export class EnvironmentInfo {
    public theme: IReadonlyTheme | undefined;   // The site color theme.
    public displayMode: DisplayMode;            // Changes when a user switches between page-edit mode and page-view mode.
    public webPartWidth: number;                // Potentially changes whenever the user resizes the browser.


    // This returns true if the selected color theme is dark (inverted), otherwise it returns false for normal themes.
    public get isInvertedTheme(): boolean {
        return (this.theme && this.theme.isInverted) ? this.theme.isInverted : false;        
    }

    //Class constructor.
    public constructor(theme: IReadonlyTheme | undefined, webPartWidth: number, displayMode: DisplayMode) {
        this.theme = theme;
        this.webPartWidth = webPartWidth;
        this.displayMode = displayMode;    
    }
}