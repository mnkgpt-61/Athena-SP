import { IColumn, IContextualMenuItem } from "office-ui-fabric-react";

export class Utils {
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
                                isChecked: i == 0 ? true : false,
                                canCheck:true
                            });
                    }
                }
            }
        }
        return filters;
    }
}