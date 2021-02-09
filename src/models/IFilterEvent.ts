import { IFilterSelected } from './IFilterSelected';

/**
 * Filter changed in Filter WebPart
 */
export interface IFilterEvent {
    selectedItems : IFilterSelected[];
}