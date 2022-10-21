import { IPropertyPaneDropdownOption } from "@microsoft/sp-property-pane";
import { WebPartContext } from "@microsoft/sp-webpart-base";
import { sp, Web } from '@pnp/sp/presets/all';
import { SPHttpClient, SPHttpClientResponse } from '@microsoft/sp-http';
export class SPService {
    constructor(private context: WebPartContext) {
        sp.setup({
            spfxContext: this.context
        });
    }
    public getSitelistNames(defaultKeyText: string, defaultKey: string, siteUrl: any): Promise<IPropertyPaneDropdownOption[]> {
       try {
            return this.context.spHttpClient.get(siteUrl + `/_api/Lists/?$select=Id,Title&$orderby Title`, SPHttpClient.configurations.v1)
                .then((response: SPHttpClientResponse) => {
                    var options: Array<IPropertyPaneDropdownOption> = new Array<IPropertyPaneDropdownOption>();
                    if (defaultKey && defaultKey.length > 0) {
                        options.push({ key: defaultKey, text: defaultKeyText });
                    }
                    return response.json().then((data) => {
                        
                        data.value.forEach(list => {
                            options.push({ key: list.Id, text: list.Title });
                        });
                        return options;
                    });
                });
        }
        catch (err) { throw err; }
    }

    public async getListItems(selectedList: string, selectedFields: any[], webUrl: any) {
        const _web = Web(webUrl);
        try {
            let selectQuery: any[] = ['Id'];
            let expandQuery: any[] = [];
            let listItems = [];
            let items: any;
            let isdocLibrary=false;
           
            for (var i = 0; i < selectedFields.length; i++) {
                switch (selectedFields[i].fieldType) {
                    case 'SP.FieldUser':
                        selectQuery.push(`${selectedFields[i].key}/Title,${selectedFields[i].key}/EMail,${selectedFields[i].key}/Name`);
                        expandQuery.push(selectedFields[i].key);
                        break;
                    case 'SP.FieldLookup':
                        selectQuery.push(`${selectedFields[i].key}/Title`);
                        expandQuery.push(selectedFields[i].key);
                        break;
                    case 'SP.Field':
                        if (selectedFields[i].key == 'FileLeafRef') {
                            selectQuery.push('File/Name');
                            expandQuery.push('File/Name');
                            selectQuery.push('FileRef');
                            isdocLibrary=true;
                        }
                        else {
                            selectQuery.push('Attachments,AttachmentFiles');
                            expandQuery.push('AttachmentFiles');
                        }
                        break;
                    default:
                        selectQuery.push(selectedFields[i].key);
                        break;
                }
            }

            items = await _web.lists.getById(selectedList).items
                .select(selectQuery.join())
                .expand(expandQuery.join())
                .top(4999)
                .getPaged();
            listItems = items.results;
            while (items.hasNext) {
                items = await items.getNext();
                listItems = [...listItems, ...items.results];
            }
            if (isdocLibrary) {

                
                    var newArray = listItems.filter((value)=>value.FileRef.split(/[#?]/)[0].split('.').pop().trim() != value.FileRef);
               console.log(newArray);
               listItems=newArray;
            }
            return listItems;
        } catch (err) {
            Promise.reject(err);
        }
    }

    public async getListItemForModal(selectedList: string, selectedFields: any[], webUrl: any, id: number) {
        const _web = Web(webUrl);
        try {
            let selectQuery: any[] = ['Id'];
            let expandQuery: any[] = [];
            let listItems = [];
            let items: any;
            for (var i = 0; i < selectedFields.length; i++) {
                switch (selectedFields[i].fieldType) {
                    case 'SP.FieldUser':
                        selectQuery.push(`${selectedFields[i].key}/Title,${selectedFields[i].key}/EMail,${selectedFields[i].key}/Name`);
                        expandQuery.push(selectedFields[i].key);
                        break;
                    case 'SP.FieldLookup':
                        selectQuery.push(`${selectedFields[i].key}/Title`);
                        expandQuery.push(selectedFields[i].key);
                        break;
                    case 'SP.Field':
                        selectQuery.push('Attachments,AttachmentFiles');
                        expandQuery.push('AttachmentFiles');
                        break;
                    default:
                        selectQuery.push(selectedFields[i].key);
                        break;
                }
            }

            //items = await sp.web.lists.getById(selectedList).items
            items = await _web.lists.getById(selectedList).items
                .getById(id)
                .select(selectQuery.join())
                .expand(expandQuery.join())
                .get();
            listItems = items;
            return listItems;
        } catch (err) {
            Promise.reject(err);
        }
    }

    public async getFields(selectedList: string, webUrl: any): Promise<any> {
        const _web = Web(webUrl);
        debugger;
        try {
           /* const allFields: any[] = await _web.lists
                .getById(selectedList)
                .fields
                .filter("Hidden eq false and ReadOnlyField eq false and Title ne 'Content Type' and Title ne 'Attachments'")
                .get();*/
                const allFields: any[] = await _web.lists
                .getById(selectedList)
                .fields
                .filter("Hidden eq false and Title ne 'Content Type' and Title ne 'Attachments' and InternalName ne '_ExtendedDescription' and Title ne 'Audience'")
                .get();
              /*  let allFields1:any[];
                allFields.forEach(element => {
                    if(element.FieldTypeKind===6)
                    allFields1.push(element);
                });*/
            return allFields;
        }
        catch (err) {
            Promise.reject(err);
        }
    }
    public async getChoiceFields(selectedList: string, webUrl: any): Promise<any> {
        const _web = Web(webUrl);
        try {
            const allFields: any[] = await _web.lists
                .getById(selectedList)
                .fields
                .filter("Hidden eq false and ReadOnlyField eq false and Title ne 'Content Type' and Title ne 'Attachments' and InternalName ne '_ExtendedDescription' and Title ne 'Audience'")
                .get();
            return allFields;
        }
        catch (err) {
            Promise.reject(err);
        }
    }

    public async getUserProfileUrl(loginName: string) {
        try {
            const properties = await sp.profiles.getPropertiesFor(loginName);
            const profileUrl = properties['PictureUrl'];
            return profileUrl;
        }
        catch (err) {
            Promise.reject(err);
            return null;
        }
    }
}
