import { IColumn, IContextualMenuItem } from "office-ui-fabric-react";
import { WebPartContext } from "@microsoft/sp-webpart-base";
import { SPHttpClient, SPHttpClientResponse } from '@microsoft/sp-http';

export class DataTableUtilities {
    constructor(
        protected context: WebPartContext
    ) { }


    public getChoiceFieldPredefinedValues = (siteUrl: string, listName: string, choiceColumn: string) => {
        let predefinedValues: IContextualMenuItem[] = [];
        return this.getFieldValues(siteUrl, listName, choiceColumn)
            .then((listDataJson) => {
                listDataJson.value[0].Choices.forEach(e => {
                    predefinedValues.push({
                        key: choiceColumn,
                        name:choiceColumn,
                        data:e,
                        isChecked: undefined,
                        canCheck: true
                    });
                });
                return predefinedValues;
            });
    }

    public getFieldValues = (siteUrl: string, listName: string, choiceColumn: string): Promise<any> => {
        let filter = "?$filter=(EntityPropertyName eq '" + choiceColumn + "')";
        return new Promise<any>((resolve, reject) => {
            this.context.spHttpClient.get(siteUrl + "/_api/web/lists/GetByID('" + listName + "')/fields" + filter, SPHttpClient.configurations.v1)
                .then(fieldData => {
                    resolve(fieldData.json());
                }).catch(err => {
                    reject(err);
                });
        });
    }

    public GetSortingMenuItems(column: IColumn, onSortColumn: (column: IColumn, isSortedDescending: string) => void): IContextualMenuItem[] {
        let menuItems = [];
        if (column.filterAriaLabel == 'SP.Field') {
            menuItems.push(
                {
                    key: 'smallToLarge',
                    name: 'Smaller to larger',
                    canCheck: true,
                    checked: column.isSorted && !column.isSortedDescending,
                    onClick: () => onSortColumn(column,'Asc' )
                },
                {
                    key: 'largerToSmall',
                    name: 'Larger to smaller',
                    canCheck: true,
                    checked: column.isSorted && column.isSortedDescending,
                    onClick: () => onSortColumn(column, 'Desc')
                }
            );
        }
        else if (column.filterAriaLabel == 'SP.FieldDateTime') {
            menuItems.push(
                {
                    key: 'oldToNew',
                    name: 'Older to newer',
                    canCheck: true,
                    checked: column.isSorted && !column.isSortedDescending,
                    onClick: () => onSortColumn(column, 'Asc')
                },
                {
                    key: 'newToOld',
                    name: 'Newer to Older',
                    canCheck: true,
                    checked: column.isSorted && column.isSortedDescending,
                    onClick: () => onSortColumn(column, 'Desc')
                }
            );
        }
        else if(column.filterAriaLabel ==  'SP.FieldMultiLineText'){
            menuItems = [];
        }
        else
        {
            menuItems.push(
                {
                    key: 'aToZ',
                    name: 'A to Z',
                    canCheck: true,
                    checked: column.isSorted && !column.isSortedDescending,
                    onClick: () => onSortColumn(column, 'Asc')
                },
                {
                    key: 'zToA',
                    name: 'Z to A',
                    canCheck: true,
                    checked: column.isSorted && column.isSortedDescending,
                    onClick: () => onSortColumn(column, 'Desc')
                }
            );
        }
        return menuItems;
    }

}

