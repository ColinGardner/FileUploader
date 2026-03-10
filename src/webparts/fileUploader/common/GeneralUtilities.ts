import { IFileInfo } from "@pnp/sp/files";
import { IFolderInfo } from "@pnp/sp/folders";
import { getGUID } from "@pnp/common";

import { ISPColumn } from "@pnp/spfx-property-controls";
import { IFieldInfo } from "@pnp/sp/presets/all";

export abstract class GeneralUtilities {

    public static readonly BRANDING_HIDE_PARAM = "KBrandingHide=true";

    public static readonly FABRIC_ASSETS_URL: string ="https://res-1.cdn.office.net:443/files/fabric-cdn-prod_20220127.003/assets/item-types-fluent/"

    public static GetUniqueId(): string {
        return getGUID();
    }

    public static RandomParam(): string {
        return `?ensureNoCache=${this.GetUniqueId()}`;
    }

    public static GetFileExtToUpper (Url: string) : string {
        return Url ? Url.split('.').pop().toUpperCase() : "";       
    }

    public static GetFileNameLessExtension(filename: string): string {
        return filename.substring(0, filename.lastIndexOf('.')) || filename;
    }

    public static IsPDF(filename: string): boolean {
        if (filename && this.GetFileExtToUpper(filename) === "PDF") {
            return true;
        }
        else {
            return false;
        }
    }
    
    public static GetDocumentAbsoluteUrl(file: IFileInfo): string {
        return file.LinkingUrl ? 
                file.LinkingUrl.split("?")[0] :
                window.location.origin + file.ServerRelativeUrl;
    }
   
    public static GetFolderAbsoluteUrl(folder: IFolderInfo): string {
        return  window.location.origin + folder.ServerRelativeUrl;
    }

    public static Contains(source: string, val: string): boolean {
        if (typeof source === 'string'){
            return source.indexOf(val) > -1;
        }
        else {
            return false;
        }        
    }

    public static ReplaceAll(source: string, val: string, replacement: string): string {
        // eslint-disable-next-line @rushstack/security/no-unsafe-regexp
        return source.replace(new RegExp(val, 'g'), replacement);
    }
   
    public static IsTextColumn(column: ISPColumn): boolean {
        let fldType : string = (column as any)["@odata.type"];

        switch (fldType) {           
            case "#SP.FieldText": return true;
            default: return false;
        }
    }

    public static IsNullOrUndefined(val: any): boolean {
        return (val === null) || (val === undefined);
    }

    public static BaseUrl(): string {
        return `${window.location.protocol}//${window.location.hostname}`;
    }

    public static NumberAsFileSize(size: number): string {        
            if (size < 1024) {
                return `${size} B`;
            }
            else {
                let i = Math.floor(Math.log(size) / Math.log(1024));
                let num : number = (size / Math.pow(1024, i));
                let round = Math.round(num);
                let res = round < 10 ? num.toFixed(2) : round < 100 ? num.toFixed(1) : round;
                return `${res} ${'KMGTPEZY'[i-1]}B`;
            }                   
    }

    public static IsMMSField(fld: IFieldInfo): boolean {
        if (fld) {
            return fld.TypeAsString === "TaxonomyFieldType" || fld.TypeAsString === "TaxonomyFieldTypeMulti";
        }
        else {
            return false;
        }
    }

    public static IsMMSFieldSingle(fld: IFieldInfo): boolean {
        if (fld) {
            return fld.TypeAsString === "TaxonomyFieldType";
        }
        else {
            return false;
        }
    }

    public static IsMMSFieldMulti(fld: IFieldInfo): boolean {
        if (fld) {
            return fld.TypeAsString === "TaxonomyFieldTypeMulti";
        }
        else {
            return false;
        }

    }


}