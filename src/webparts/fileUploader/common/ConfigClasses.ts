
import { WebPartContext } from "@microsoft/sp-webpart-base";
import { DisplayMode } from "@microsoft/sp-core-library";
import { IReadonlyTheme } from '@microsoft/sp-component-base';
import { IFieldInfo, IWebInfo, SPFI } from "@pnp/sp/presets/all";
import strings from "FileUploaderWebPartStrings";
import { MessageBarType } from "@fluentui/react";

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

export class ProcessingOutcome {
    public obj: any;
    public messageType: MessageBarType;
    public msg: string;
    public title: string;

    public get success(): boolean {
        return this.messageType === MessageBarType.success;
    }

    public get error(): boolean {
        return this.messageType === MessageBarType.error;
    }

    public get warning(): boolean {
        return this.messageType === MessageBarType.warning;
    }

   
    public get info(): boolean {
        return this.messageType === MessageBarType.info;
    }

    constructor(obj: any, messageType: MessageBarType, msg: string, title : string = ""){
        this.obj = obj;
        this.messageType = messageType;
        this.msg = msg;
        this.title = title;
    }

    public static ErrorOutcome(reason: any, attemptedAction: string): ProcessingOutcome {
        console.log(reason);
        return new ProcessingOutcome(reason, MessageBarType.error, attemptedAction, strings.AN_ERROR_HAS_OCCURRED)
    }

}

export class FieldPropertyMapping {
    public fieldInternalName: string;
    public fieldValue: any;

    public constructor (fieldInternalName: string, fieldValue: any) {
        this.fieldInternalName = fieldInternalName;
        this.fieldValue = fieldValue;
    }
}