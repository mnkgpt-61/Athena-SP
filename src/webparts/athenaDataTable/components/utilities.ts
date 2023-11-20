
import { IColumn, IContextualMenuItem } from "office-ui-fabric-react";
import { WebPartContext } from "@microsoft/sp-webpart-base";
import { SPHttpClient, SPHttpClientResponse } from '@microsoft/sp-http';
export class Utils {
    constructor(
        protected context: WebPartContext,

    ) { }


    private _IsValuePresented(currentValues: IContextualMenuItem[], newValue: string): boolean {

        for (let i = 0; i < currentValues.length; i++) {
            if (currentValues[i].key == newValue) {
                return true;
            }
        }
        return false;
    }
    public GetFilterValues(column: IColumn, arrayObjects: any[], onFilterClickCallback?: (ev?: React.MouseEvent<HTMLElement>, item?: IContextualMenuItem) => void): IContextualMenuItem[] {

        let filters: IContextualMenuItem[] = [];
        for (let i = 0; i < arrayObjects.length; i++) {
            let item = arrayObjects[i];
            let value: string = item[column.key];
            if (item[column.key]) {
                //in case we have specific column, we can add more complex logic
                if (column.data == "Taxonomy") {
                    let columnValue: string = item[column.key];
                    let valuesAsStrings: string[] = columnValue.split(";");
                    valuesAsStrings.map((termValue) => {
                        termValue = termValue.trim();
                        if (termValue && !this._IsValuePresented(filters, termValue)) {
                            filters.push(
                                {
                                    key: termValue,
                                    name: termValue,
                                    data: column.key,
                                   // onClick: onFilterClickCallback,
                                    isChecked: i == 0 ? true : false,
                                    canCheck:true
                                });
                        }
                    });
                }
                else {
                    if (!this._IsValuePresented(filters, value)) {
                        filters.push(
                            {
                                key: value,
                                name: value,
                                data: column.key,
                               // onClick: onFilterClickCallback,
                                isChecked: undefined,
                                canCheck:true
                            });
                    }
                }
            }
        }
        return filters;
    }

    public getChoiceFieldPredefinedValues=(siteUrl:string,listName:string,choiceColumn:string)=>{


        let values: IContextualMenuItem[] = [];
       return this.getListFields(siteUrl,listName,choiceColumn)
             .then((listDataJson) => {
            //  resolve(listDataJson);
            listDataJson.value[0].Choices.forEach(e=>{
                values.push({
                    key: e,
                    name: e,
                    data: choiceColumn,
                   // onClick: onFilterClickCallback,
                    isChecked: undefined,
                    canCheck:true
                });
            });
            return values;
            });



    }

    // public getListFields(siteUrl:string,listName:string,choiceColumn:string): Promise<any> {
    //     let filter="?$filter=(EntityPropertyName eq '"+choiceColumn+"')";
    //     return new Promise<any>((resolve, reject) => {
    //         this.context.spHttpClient.get(siteUrl + "/_api/web/lists/GetByID('" + listName + "')/fields" + filter, SPHttpClient.configurations.v1)
    //         .then(listData => {
    //         return listData.json().then((listDataJson) => {
    //           resolve(listDataJson);
    //         });
    //       }).catch(err => {
    //         reject(err);
    //         // AppInsightsService.trackException(this.serviceScope, err);
    //       });
    //     });
    //   }

    public getListFields(siteUrl:string,listName:string,choiceColumn:string) {
            let filter="?$filter=(EntityPropertyName eq '"+choiceColumn+"')";

             return  this.context.spHttpClient.get(siteUrl + "/_api/web/lists/GetByID('" + listName + "')/fields" + filter, SPHttpClient.configurations.v1)
                .then(listData => {
                return listData.json();

              });

          }

          public GetSortingMenuItems(column: IColumn, onSortColumn: (column: IColumn, isSortedDescending: string) => void): IContextualMenuItem[] {
            let menuItems = [];
            if (column.filterAriaLabel == 'SP.Field') {
                menuItems.push(
                    {
                        key: 'smallToLarger',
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
            else
            //(column.data == String)
            // NOTE: in case of 'complex columns like Taxonomy, you need to add more logic'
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

