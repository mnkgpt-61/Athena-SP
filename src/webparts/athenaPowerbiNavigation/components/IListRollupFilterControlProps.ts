// Athena imports
import { IFilterControlOptions } from '../../../models/IFilterControlOptions';

export interface IListRollupFilterControlProps {
    displayLayout: string;
    element: IFilterControlOptions;
    onChange: (event: any, item: any, id: string, isMulti: boolean) => void;
    defaultSelectedKey ?: string;
}
