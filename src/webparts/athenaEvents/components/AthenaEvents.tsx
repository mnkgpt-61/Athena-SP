import * as React from 'react';
import styles from './AthenaEvents.module.scss';
import { IAthenaEventsProps } from './IAthenaEventsProps';
import { ICalendarEvent } from '../../../models/ICalendarEvent';
import { ICalendarService } from '../../../models/ICalendarService';
import { DisplayMode } from '@microsoft/sp-core-library';
import * as strings from "AthenaEventsWebPartStrings";
import { WebPartTitle } from "@pnp/spfx-controls-react/lib/WebPartTitle";
import { IReadonlyTheme } from '@microsoft/sp-component-base';
import { Placeholder } from "@pnp/spfx-controls-react/lib/Placeholder";
import { FocusZone, FocusZoneDirection } from 'office-ui-fabric-react/lib/FocusZone';
import { List } from 'office-ui-fabric-react/lib/List';
import { css } from 'office-ui-fabric-react/lib/Utilities';
const SpinnerControl = React.lazy(() => import('office-ui-fabric-react/lib/Spinner').then(({ Spinner }) => ({ default: Spinner })));
const EventCardControl = React.lazy(() => import('../../../components/EventCard').then(({ EventCard }) => ({ default: EventCard })));
const PaginationControl = React.lazy(() => import('../../../components/Pagination').then(({ Pagination }) => ({ default: Pagination })));
const FilmstripLayoutControl = React.lazy(() => import('../../../components/filmstripLayout').then(({ FilmstripLayout }) => ({ default: FilmstripLayout })));
import EventCalendar from '../../../components/Calendar/EventCalendar';
import { BrowserUtilities } from '../../../framework/BrowserUtilities';


export interface IAthenaEventsState {
  events: ICalendarEvent[];
  error: any | undefined;
  isLoading: boolean;
  currentPage: number;
}
const MaxMobileWidth: number = 480;

export default class AthenaEvents extends React.Component<IAthenaEventsProps, IAthenaEventsState> {
  constructor(props: IAthenaEventsProps) {
    super(props);
    this.state = {
      isLoading: false,
      events: [],
      error: undefined,
      currentPage: 1
    };
  }

  public componentDidMount(): void {
    this._loadEvents();
  }

  public componentDidUpdate(prevProps: IAthenaEventsProps, prevState: IAthenaEventsState): void {
    const prevProvider: ICalendarService = prevProps.provider;
    const currProvider: ICalendarService = this.props.provider;
    const settingsHaveChanged: boolean = prevProvider.Name !== currProvider.Name ||
      prevProvider.EventRange.DateRange !== currProvider.EventRange.DateRange ||
      prevProvider.MaxTotal !== currProvider.MaxTotal;
    if (settingsHaveChanged) {
      this._loadEvents();
    }

  }
  public render(): React.ReactElement<IAthenaEventsProps> {
    const { semanticColors }: IReadonlyTheme = this.props.themeVariant;
    const isEditMode = this.props.displayMode;

    if (!this.props.isConfigured && window.location.search.indexOf("Mode=Edit") >= 0) {
      return <React.Suspense fallback={<div>{strings.LoadingText}</div>}> <Placeholder
        iconName='Edit'
        iconText={strings.PlaceholderIconText}
        description={strings.PlaceholderDescription}
        buttonLabel={strings.PlaceholderButton}
        onConfigure={this._onConfigure} /></React.Suspense>;
    }
    else {
      return (<React.Suspense fallback={<div>{strings.LoadingText}</div>}>
        <div className={css(styles.athenaEvents, styles.webPartChrome)} style={{ backgroundColor: semanticColors.bodyBackground }}>
          <div className={css(styles.webPartHeader, styles.headerSmMargin)}>
            <WebPartTitle displayMode={this.props.displayMode}
              title={this.props.WPTitle}
              updateProperty={this.props.updateProperty}
            />
          </div>
          <div className={styles.content}>
            {this._renderContent()}
          </div>
        </div>
      </React.Suspense>
      );
    }
  }

  private _onConfigure = () => {
    this.props.context.propertyPane.open();
  }
  private _renderContent(): JSX.Element {
    const isNarrow: boolean = this.props.clientWidth < MaxMobileWidth;

    const { displayMode } = this.props;
    const { events, isLoading, error } = this.state;

    const isEditMode: boolean = displayMode === DisplayMode.Edit;
    const hasErrors: boolean = error !== undefined;
    const hasEvents: boolean = events.length > 0;

    if (isLoading) {
      return (<div className={styles.spinner}><SpinnerControl label={strings.Loading} /></div>);
    }

    if (hasErrors) {
      if (!isEditMode) {
        return (<div className={styles.errorMessage}>{strings.ErrorMessage}</div>);
      } else {
        return this._renderError();
      }
    }

    if (!hasEvents) {
      return (<div className={styles.emptyMessage}>{strings.NoEventsMessage}</div>);
    }

    if (this.props.template == 'calendar') {

      if (isNarrow && !(BrowserUtilities.IsTablet())) {
        return this._renderNarrowList();
      } else {
        return this._renderCalendar();
      }

    } else {
      if (isNarrow) {
        return this._renderNarrowList();
      }
      else {
        return this._renderNormalList();
      }
    }



  }
  private _renderError(): JSX.Element {
    let errorMsg: string = strings.ErrorMessage;
    return (<div className={styles.errorMessage} >
      <div className={styles.moreDetails}>
        {errorMsg}
      </div>
    </div>);
  }
  private _renderNarrowList(): JSX.Element {
    const {
      events,
      currentPage
    } = this.state;

    const maxEvents = 3;
    // if we're in edit mode, let's not make the events clickable
    const isEditMode: boolean = this.props.displayMode === DisplayMode.Edit;

    let pagedEvents: ICalendarEvent[] = events;
    let usePaging: boolean = false;

    if (maxEvents > 0 && events.length > maxEvents) {
      // calculate the page size
      const pageStartAt: number = maxEvents * (currentPage - 1);
      const pageEndAt: number = (maxEvents * currentPage);

      pagedEvents = events.slice(pageStartAt, pageEndAt);
      usePaging = true;
    }

    return (<FocusZone
      direction={FocusZoneDirection.vertical}
      isCircularNavigation={false}
      data-automation-id={"narrow-list"}
      aria-label={isEditMode ? strings.FocusZoneAriaLabelEditMode : strings.FocusZoneAriaLabelReadMode}
    >
      <List
        items={pagedEvents}
        onRenderCell={(item, _index) => (
          <EventCardControl
            isEditMode={isEditMode}
            event={item}
            isNarrow={true}
            themeVariant={this.props.themeVariant}
          />
        )} />
      {usePaging &&
        <PaginationControl
          showPageNum={false}
          currentPage={currentPage}
          itemsCountPerPage={maxEvents}
          totalItems={events.length}
          onPageUpdate={this._onPageUpdate} />
      }
    </FocusZone>
    );
  }
  private _onPageUpdate = (pageNumber: number): void => {
    this.setState({
      currentPage: pageNumber
    });
  }
  private _renderNormalList(): JSX.Element {
    const {
      events } = this.state;
    const isEditMode: boolean = this.props.displayMode === DisplayMode.Edit;

    return (<div>
      <div>
        <div role="application">
          <FilmstripLayoutControl
            ariaLabel={strings.FilmStripAriaLabel}
            clientWidth={this.props.clientWidth}
            themeVariant={this.props.themeVariant}
          >
            {events.map((event: ICalendarEvent, index: number) => {
              return (<EventCardControl
                key={`eventCard${index}`}
                isEditMode={isEditMode}
                event={event}
                isNarrow={false}
                themeVariant={this.props.themeVariant} />
              );
            })}
          </FilmstripLayoutControl>
        </div>
      </div>
    </div>);
  }

  private async _loadEvents(): Promise<void> {
    const dataprovider: ICalendarService = this.props.provider;
    if (dataprovider) {
      this.setState({
        isLoading: true
      });
      try {
        let eventsArray = await dataprovider.getEvents();
        if (dataprovider.MaxTotal > 0) {
          eventsArray = eventsArray.slice(0, dataprovider.MaxTotal);
        }
        this.setState({
          isLoading: false,
          error: undefined,
          events: eventsArray
        });
        return;
      }
      catch (error) {
        console.log("Exception returned by getEvents", error.message);
        this.setState({
          isLoading: false,
          error: error.message,
          events: []
        });
      }
    }
  }
  private _renderCalendar(): JSX.Element {
    console.log(this.props.listfielddata);
    return (
      <EventCalendar
      event={this.state.events}
      category={this.props.listfielddata}>
      </EventCalendar>
    );
  }


}
