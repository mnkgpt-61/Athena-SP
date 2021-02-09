
export interface IFilterReturnMulti {
    options: string[];
}

export interface IFilterReturn {
    DropDownSingle : string[];
    DropDownMulti: IFilterReturnMulti[];
}