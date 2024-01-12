import { IPropertyPaneDropdownOption } from "@microsoft/sp-property-pane";
import { WebPartContext } from "@microsoft/sp-webpart-base";
import {  sp,Web } from '@pnp/sp/presets/all';
import { SPHttpClient, SPHttpClientResponse } from '@microsoft/sp-http';
export class SPService {
    constructor(private context: WebPartContext) {
        sp.setup({
            spfxContext: this.context as any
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

    public async getListItems(selectedList: string, selectedFields: any[], webUrl: any, organizerView, wpFilter: string, refreshWPAfterPast: boolean) {
        const _web = Web(webUrl);
        try {
            let selectQuery: any[] = ['Id'];
            let expandQuery: any[] = [];
            let filterQuery: any[] = [];
            let listItems = [];
            let items: any;
            let isDoc = false;
            for (var i = 0; i < selectedFields.length; i++) {
                switch (selectedFields[i].fieldType) {
                    case 'SP.FieldDateTime':
                        if (selectedFields[i].key == 'AthenaEventStartTime' && organizerView == true) {
                            selectQuery.push(selectedFields[i].key);
                            if (!refreshWPAfterPast)
                                filterQuery.push(`${selectedFields[i].key} ge datetime'` + new Date().toISOString() + `'`);
                            else
                                filterQuery.push(`${selectedFields[i].key} lt datetime'` + new Date().toISOString() + `'`);
                        }
                        else {
                            selectQuery.push(selectedFields[i].key);
                        }
                        break;
                    case 'SP.FieldUser':
                        if (selectedFields[i].key == 'AthenaEventOrganizer' && organizerView == true) {
                            let itemsUserEmail: any;
                            let selectQueryforOrganizerView: any[] = ['Title'];
                            let filterQueryforOrganizerView: any[] = [];
                            filterQueryforOrganizerView.push("substringof('" + this.context.pageContext.user.email + "',UserEmails)");
                            itemsUserEmail = await _web.lists.getByTitle("AthenaTrainingUserMapping").items
                                .filter(filterQueryforOrganizerView.join())
                                .select(selectQueryforOrganizerView.join())
                                .top(4999).getPaged();
                            selectQuery.push(`${selectedFields[i].key}/Title,${selectedFields[i].key}/EMail,${selectedFields[i].key}/Name`);
                            if (itemsUserEmail.results.length > 0) {
                                let dynamicFilter;
                                dynamicFilter = `(AthenaEventOrganizer/EMail eq '${this.context.pageContext.user.email}'`;
                                for (let j = 0; j < itemsUserEmail.results.length; j++) {
                                    if (dynamicFilter != undefined)
                                        dynamicFilter = dynamicFilter + " or AthenaEventOrganizer/EMail eq '" + itemsUserEmail.results[j].Title + "'";
                                    else
                                        dynamicFilter = " or AthenaEventOrganizer/EMail eq '" + itemsUserEmail.results[j].Title + "'";
                                }
                                dynamicFilter = dynamicFilter + ")";
                                filterQuery.push(dynamicFilter);
                            }
                            else
                                filterQuery.push(`${selectedFields[i].key}/EMail eq '${this.context.pageContext.user.email}'`);
                            expandQuery.push(`${selectedFields[i].key}/EMail`);
                        }
                        else {
                            selectQuery.push(`${selectedFields[i].key}/Title,${selectedFields[i].key}/EMail,${selectedFields[i].key}/Name`);
                            expandQuery.push(selectedFields[i].key);
                        }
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
                            if (wpFilter != null && wpFilter != "") {
                                wpFilter = wpFilter + " and ContentType ne 'Folder'";
                                filterQuery.push(wpFilter);
                                isDoc = true;
                            }
                            else
                                filterQuery.push("ContentType ne 'Folder'");
                        }
                        else if (selectedFields[i].key == 'ID') {
                            selectQuery.push(selectedFields[i].key);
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
            if (wpFilter != null && wpFilter != "" && !isDoc)
                filterQuery.push(wpFilter);
            items = await _web.lists.getById(selectedList).items
                .select(selectQuery.join())
                .expand(expandQuery.join())
                .filter(organizerView ? filterQuery.join(" and ") : filterQuery.join())
                .top(4999)
                .getPaged();
            listItems = items.results;
            while (items.hasNext) {
                items = await items.getNext();
                listItems = [...listItems, ...items.results];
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
                        if (selectedFields[i].key == 'FileLeafRef') {
                            selectQuery.push('File/Name');
                            expandQuery.push('File/Name');
                            selectQuery.push('FileRef');
                        }
                        else if (selectedFields[i].key == 'ID') {
                            selectQuery.push(selectedFields[i].key);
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
        try {
            const allFields: any[] = await _web.lists
                .getById(selectedList)
                .fields
                .filter("Hidden eq false and Title ne 'Content Type' and Title ne 'Attachments' and InternalName ne '_ExtendedDescription' and Title ne 'Audience'")
                .get();
            let selectedFields = [];
            allFields.forEach((value, index) => {
                if (value.Title !== "Edit" && value.Title !== "Version" && value.Title !== "Item Child Count"
                    && value.Title !== "Folder Child Count" && value.Title !== "Label setting" && value.Title !== "Retention label"
                    && value.Title !== "Retention label Applied" && value.Title !== "Label applied by" && value.Title !== "Item is a Record"
                    && value.Title !== "App Created By" && value.Title !== "App Modified By" && value.InternalName !== "LinkFilenameNoMenu" && value.InternalName != "LinkTitleNoMenu"
                    && value.InternalName !== "ParentLeafName" && value.InternalName !== "ParentVersionString" && value.InternalName !== "_LikeCount" && value.InternalName !== "_CommentCount"
                    && value.InternalName !== "_DisplayName" && value.InternalName !== "LinkFilename" && value.InternalName !== "_CopySource" && value.InternalName != "_ModernAudienceAadObjectIds") {
                    selectedFields.push(value);
                }
            });
            return selectedFields;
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
