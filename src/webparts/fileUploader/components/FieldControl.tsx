import * as React from 'react';
import strings from 'FileUploaderWebPartStrings';
import { DatePicker, TextField} from 'office-ui-fabric-react';
import { FieldTypes, IFieldInfo } from '@pnp/sp/presets/all';
import { TaxonomyPicker, IPickerTerms } from "@pnp/spfx-controls-react/lib/TaxonomyPicker";
import { GeneralUtilities } from '../common/GeneralUtilities';



export interface IFieldControlProps {   
    context: any;
    field: IFieldInfo;
    value: any;
    setValue: (field: IFieldInfo, value: any) => void;
}


export class FieldControl extends React.Component<IFieldControlProps, {}> {

    private get field(): IFieldInfo {
        return this.props.field;
    }

    private get fieldValue(): any {
        return this.props.value;
    }

    private get textFieldControl(): JSX.Element {
        return  <TextField
                    label={this.field.Title}
                    value={this.fieldValue}
                    onChange={(event: any, newValue?: string)=> {
                        this.props.setValue(this.field, newValue);
                    }}
                />;
    }

    private get dateFieldControl(): JSX.Element {
        return  <DatePicker   
                    label={this.field.Title}                
                    placeholder={strings.SELECT_A_DATE}                    
                    value={this.fieldValue}
                    onSelectDate={(date: Date | null | undefined) => {
                        this.props.setValue(this.field, date);
                    }}          
                />
    }

    private get mmsFieldControl(): JSX.Element {
        const termSetId : string = (this.field as any).TermSetId;
        
        return  <TaxonomyPicker 
                    panelTitle={this.field.Title}
                    termsetNameOrID={termSetId}                    
                    label={this.field.Title}
                    context={this.props.context}
                    onChange={(newValue?: IPickerTerms) => {
                       this.props.setValue(this.field, newValue)
                    }}                    
                    isTermSetSelectable={false} 
                />
    }

    private get childControls(): JSX.Element {
        switch (this.field.FieldTypeKind) {
            case FieldTypes.Text : return this.textFieldControl;
            case FieldTypes.DateTime: return this.dateFieldControl;
            default: {
                if (GeneralUtilities.IsMMSFieldSingle(this.field)) {
                    return this.mmsFieldControl;
                }
                else {
                    return null;
                }
            }
        }
    }

    public render(): React.ReactElement<IFieldControlProps> { 
        return this.childControls;
    }

}