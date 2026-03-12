import * as React from 'react';
import strings from 'FileUploaderWebPartStrings';
import { ContextualMenu, Dialog, DialogType, IDialogContentProps, MessageBarType, PrimaryButton, Separator} from 'office-ui-fabric-react';
import { ContextInfo, FieldPropertyMapping, ProcessingOutcome } from '../common/ConfigClasses';
import { IFieldInfo, IFileAddResult } from '@pnp/sp/presets/all';
import { FieldControl } from './FieldControl';


export interface IPropertiesDialogProps {   
    contextInfo: ContextInfo;
    libraryId: string;
    listFields: IFieldInfo[];
    file: File;
    onClose: () => void;    
    onOutcome: (outcome: ProcessingOutcome) => void;
}

export interface IPropertiesDialogState {      
    fieldValueMappings: FieldPropertyMapping[];
}

export class PropertiesDialog extends React.Component<IPropertiesDialogProps, IPropertiesDialogState> {

    constructor(props: IPropertiesDialogProps | Readonly<IPropertiesDialogProps>){
        super(props);          
        this.state ={ fieldValueMappings: this.initialFieldMappings }
    }

    private get contextInfo(): ContextInfo {
        return this.contextInfo;
    }

    private get initialFieldMappings(): FieldPropertyMapping[] {
        const mappings: Array<FieldPropertyMapping> = new Array<FieldPropertyMapping>();
        if (this.listFields && this.listFields.length > 0) {
            this.listFields.forEach((fld: IFieldInfo) => {
                mappings.push(new FieldPropertyMapping(fld.InternalName, undefined));
            });
        }
        return mappings;
    }

    private fieldControl(field: IFieldInfo): JSX.Element {
        const mapping: FieldPropertyMapping = this.fieldMappings.find(m => m.fieldInternalName === field.InternalName);
        return  <FieldControl
                    field={field}
                    value={mapping.fieldValue}
                    context={this.props.contextInfo.webPartContext}
                    setValue={(field: IFieldInfo, value: any) => {                      
                        const update: FieldPropertyMapping[] = this.fieldMappings;
                        const index: number = this.fieldMappings.findIndex(m => m.fieldInternalName === field.InternalName);
                        update[index] = new FieldPropertyMapping(field.InternalName, value);
                        this.fieldMappings = update;
                    }}
                />;

    }

    private get fieldControls(): JSX.Element[] {
        const controls: Array<JSX.Element> = new Array<JSX.Element>();
        if (this.listFields && this.listFields.length > 0) {
            this.listFields.forEach((fld: IFieldInfo) => {
               controls.push(this.fieldControl(fld));
            });
        }
        return controls;
    }

    private get fieldMappings(): FieldPropertyMapping[] {
        return this.state.fieldValueMappings;
    }

    private set fieldMappings(value: FieldPropertyMapping[]) {
        this.setState({fieldValueMappings : value});
    }

    private get listFields(): IFieldInfo[] {
        return this.props.listFields;
    }
   
    private get canSave(): boolean {
        return this.fieldMappings.find(m => !m.fieldValue) === undefined
    }

    private get dialogContentProps(): IDialogContentProps {
        return {
            type: DialogType.close,            
            title: strings.SET_DOCUMENT_PROPERTIES
        };
    }


    private async saveDocument(): Promise<void> {  
        try {
            const file = this.props.file;
            const res: IFileAddResult = await this.contextInfo.sp.web.lists.getById(this.props.libraryId).rootFolder.files.addUsingPath(file.name, file, {Overwrite: true});
            const outcome: ProcessingOutcome = new ProcessingOutcome(res, MessageBarType.success, strings.FILE_UPLOADED_MESSAGE, strings.FILE_UPLOADED);
            this.props.onOutcome(outcome);
        }
        catch (error: any) {
            const errorOutcome: ProcessingOutcome = ProcessingOutcome.ErrorOutcome(error, "Whilst attempting to upload the file")
            this.props.onOutcome(errorOutcome);
        }
       
    }
  

    private get saveButton(): JSX.Element {
        return  <PrimaryButton 
                    disabled={!this.canSave}
                    onClick={() => {
                       this.saveDocument();                       
                    }} 
                    text={strings.SAVE} 
                />
    }

    private get cancelButton(): JSX.Element {
        return  <PrimaryButton 
                    onClick={() => {
                        this.props.onClose();
                    }} 
                    text={strings.CANCEL} 
                />;
    }
  
    private get footerTable(): JSX.Element {
        return  <table cellPadding={0} cellSpacing={0} style={{width: "100%"}}>
                    <tr>            
                        <td style={{width: "100%", textAlign: "left"}}/>                                                  
                        <td style={{paddingLeft: 6}}>
                            {this.saveButton}
                        </td>
                        <td style={{paddingLeft: 6}}>
                            {this.cancelButton}
                        </td>
                    </tr>
                </table>;
    }


    private get dialogControls(): JSX.Element {
        return  <>                    
                  {this.fieldControls}
                </>;
    }

    private get dialog(): JSX.Element {
        return  <Dialog 
                    maxWidth={550}
                    minWidth={550}  
                    modalProps={{
                        isBlocking: true,
                        dragOptions: {
                            moveMenuItemText: 'Move',
                            closeMenuItemText: strings.CLOSE,
                            menu: ContextualMenu,
                        }
                    }}                
                    dialogContentProps={this.dialogContentProps}
                    hidden={false}
                    onDismiss={() => {
                        this.props.onClose();
                    }}
                >
                    {this.dialogControls}
                   
                    <Separator styles={{root: {margin: 0}}} />
                    {this.footerTable}                        
                    
                </Dialog>;
    }
    
    private get childControls() : JSX.Element {
        return this.dialog;
    }

    public render(): React.ReactElement<IPropertiesDialogProps> { 
        return this.childControls;
    }

}