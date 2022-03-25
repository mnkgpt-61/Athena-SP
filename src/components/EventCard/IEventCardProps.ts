import { ICalendarEvent } from "../../models/ICalendarEvent";
import { IReadonlyTheme } from '@microsoft/sp-component-base';

export interface IEventCardProps {
    isEditMode: boolean;
    event: ICalendarEvent;
    isNarrow: boolean;
    themeVariant?: IReadonlyTheme;
}
