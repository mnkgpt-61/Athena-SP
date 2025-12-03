// Athena imports
import { IPBIAppNavControlOptions } from '../../../models/IPBIAppNavControlOptions';

export interface IPBIAppNavControlProps {
    elements: IPBIAppNavControlOptions[];
  //  onChange: (event: any, item: any, id: string) => void;
   onChange?:(event: any, item: any, selectedKey?: string) => void;
   orientationOfNavigation:boolean;
}
