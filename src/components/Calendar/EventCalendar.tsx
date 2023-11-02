import * as React from "react";
import { IEventCalendarProps } from "./IEventCalendarProps";
import * as moment from "moment-timezone";
import 'react-big-calendar/lib/css/react-big-calendar.css';
import { Calendar as MyCalendar, momentLocalizer } from 'react-big-calendar';
import { Customizer} from "office-ui-fabric-react/lib/Utilities";
require('./Calendar.module.scss');
import styles from './EventCalendar.module.scss';
import { ActionButton, DatePicker, DocumentCard, DocumentCardTitle, Dropdown, FocusZone, HoverCard, HoverCardType, IDatePickerStyles, IDropdownOption,  IIconProps, Icon, Stack } from "office-ui-fabric-react";
import { ICalendarEvent } from "../../models/ICalendarEvent";
import DOMPurify from 'dompurify';
import { AgendaView } from "./CustomAgendaView";
import * as strings from "AthenaEventsWebPartStrings";

export interface IEventCalendarState {
  eventData: ICalendarEvent[];
  categorySelected: string;
  allEvents: ICalendarEvent[];
  selectedDate: Date;
  selectedView: string;
}
const localizer = momentLocalizer(moment);

export default class EventCalendar extends React.Component<IEventCalendarProps, IEventCalendarState> {
  constructor(props: IEventCalendarProps) {
    super(props);
    this.state = {
      eventData: [],
      categorySelected: "All",
      allEvents: [],
      selectedDate: moment().startOf('day').toDate(),
      selectedView: 'month'

    };

  }
  public dayPropGetter = (date: Date) => {
    return {
      className: styles.dayPropGetter
    };
  }
  public async componentDidMount() {
    let allEventsData = this.props.event.map(ev => ({
      ...ev,
      start: moment(ev.start).toDate(),
      end: moment(ev.end).toDate()
    }));
    this.setState({ eventData: allEventsData, allEvents: allEventsData });
  }

  public eventStyleGetter = (event): any => {
    let style: any = {
      backgroundColor: event.color,
      borderRadius: '5px',
      opacity: 1,
      color: '#000000',
      borderWidth: '1.1px',
      borderStyle: 'solid',
      borderColor: event.color,
      borderLeftWidth: '6px',
      display: 'block'
    };

    return {
      style: style
    };
  }



  private renderEvent = ({ event }) => {

    /**
     * @returns {JSX.Element}
     */
    const onRenderPlainCard = (): JSX.Element => {
      const selectedEvent = (): void => {
        window.location.href = event.url;
      };
      let start = event.start;
      let end = event.end;
      let allDay = event.allDay;
      let offset = moment().utcOffset();
      const eventDate: moment.Moment = moment.utc(start).utcOffset(offset);
      let dateString: string = allDay ? eventDate.format("dddd, MMMM Do YYYY") : eventDate.format("llll");
      var UserTimeZone = moment.tz.guess();
      var userTZName = moment.tz(UserTimeZone).zoneAbbr();
      let eventDuration = null;
      if (moment.utc(end).diff(moment.utc(start), 'hours') < 24) {
        if (moment.utc(end).diff(moment.utc(start), 'hours') <= 1)
          eventDuration = moment.utc(end).diff(moment.utc(start), 'hours') + ' hour';
        else
          eventDuration = moment.utc(end).diff(moment.utc(start), 'hours') + ' hours';
      }
      else {
        if (moment.utc(end).diff(moment.utc(start), 'days') <= 1)
          eventDuration = moment.utc(end).diff(moment.utc(start), 'days') + ' day';
        else
          eventDuration = moment.utc(end).diff(moment.utc(start), 'days') + ' days';
      }
      const addEventIcon: IIconProps = {
        iconName: 'AddEvent',
        styles: {
          root: {
            color: '#FBB0B8',
            fontSize: '14px',
            fontWeight: 800
          }
        }
      };

      const iconStyles = {
        width: '16px',
        height: '16px',
        marginRight: '10px',
        fontSize: 'Medium',
        fontWeight: 500,
        verticalAlign: 'top',
        marginReft: '10px'
      };
      return (
        <div className={styles.plainCard}>
          <DocumentCard>
            <FocusZone>
              <div >
                <DocumentCardTitle
                  title={event.title}
                  className={styles.cardheading}
                />

                <p className={styles.eventDatetimeDetails}>
                  <Icon iconName="Clock" style={iconStyles} />
                  <span className={styles.titleDate}>{dateString}  ({userTZName})</span>
                </p>

                <p className={styles.eventLocation} title={event.location}>
                  <Icon iconName="POI" style={iconStyles} />

                  {event.location}
                </p>

                <p className={styles.eventType}>
                  <Icon iconName="Backlog" style={iconStyles} />
                  {event.category}
                </p>

                <p className={styles.eventType}>
                  <Icon iconName="Timeline" style={iconStyles} />{eventDuration}
                </p>

                <div className={styles.overlaytext} dangerouslySetInnerHTML={{ __html: DOMPurify.sanitize(event.description) }} />
              </div>

              <div className={styles.cardfooter}>
                <div className={styles.cardfooteritem}></div>
                <div className={styles.cardfooteritem}>
                  <ActionButton
                    className={styles.regbtnNormalCard}
                    iconProps={addEventIcon}
                     ariaLabel={strings.RegisterAriaLabel}
                    onClick={selectedEvent}
                  >
                    {strings.RegisterButtonLabel}
                  </ActionButton>
                </div>
              </div>
            </FocusZone>
          </DocumentCard>
        </div>
      );
    };

    return (
      <div style={{ height: 22 }}>
        <HoverCard
          cardDismissDelay={500}
          type={HoverCardType.plain}
          plainCardProps={{ onRenderPlainCard: onRenderPlainCard }}
          onCardHide={(): void => {}}
          instantOpenOnClick
        >
          <label className={styles.eventTitleLabel} >{event.title}</label>
        </HoverCard>
      </div>
    );
  }

  public filterBasedOnCategory = (event: React.FormEvent<HTMLDivElement>, item: IDropdownOption) => {

    let filteredEvents: ICalendarEvent[] = [];
    if (item.text == 'All') {
      filteredEvents = this.state.allEvents;

    }
    else {
      this.state.allEvents.forEach(ev => {
        if (ev.category == item.key) {
          filteredEvents.push(ev);
        }

      });
    }
    this.setState({ eventData: filteredEvents, categorySelected: item.text });
  }

  public handleSelectedDate = (date) => {
    this.setState({ selectedDate: date });
  }

  public CustomToolbar = (toolbar) => {

    const availableViews = [
      { key: 'month', text: 'Month' },
      { key: 'week', text: 'Week' },
      { key: 'agenda', text: 'Agenda' },
    ];
    const datePickerStyles: IDatePickerStyles = {
      root: {
        display: 'inline-flex',
      },
      textField: {
        '.ms-TextField-field': {
          display: 'none'
        },
        '.ms-TextField-fieldGroup': {
          border: 'none',
          width: '1%'
        }
      },
      callout: "",
      icon: ""
    };

    let categoryAndViewDpdnStyles = {
        dropdown: {
          width: 200,
          display: 'inline-block'
        },
        title: {
          borderColor: '#ccc',
          borderRadius: '6px',
          height: '31px'
        },
    };
    let categoryOptions: IDropdownOption[] = this.props.category;
    const goToPrev = () => {
      toolbar.onNavigate('PREV');
    };

    const goToNext = () => {
      toolbar.onNavigate('NEXT');
    };

    const handleViewChange = (view) => {

      if (toolbar.onView) {
        toolbar.onView(view);
      }
      this.setState({ selectedView: view });
    };
    const goToToday = () => {
      const now = new Date();
      if (toolbar.onNavigate) {
        toolbar.onNavigate('TODAY', now);
      }
    };

    return (
      <div className="rbc-toolbar" style={{ justifyContent: 'left', rowGap: '1em' }}>
        <span className="rbc-btn-group">

          <button type="button" onClick={goToPrev}>
            <Icon iconName="ChevronLeftMed" />
          </button>
          <button type="button" onClick={goToNext}>
            <Icon iconName="ChevronRightMed" />
          </button>
          <button type="button" onClick={goToToday}>
            {strings.BtnTodayInCalendar}
          </button>
        </span>
        <span className="rbc-toolbar-label" style={{ display: 'flex', columnGap: '2em', alignItems: 'center', justifyContent: 'center' }}>
          <span>{toolbar.label}</span>
          <DatePicker
            placeholder="Select date"
            style={{ display: 'inline-block' }}
            onSelectDate={this.handleSelectedDate}
            value={this.state.selectedDate}
            styles={datePickerStyles}
          /></span>


        <span className="rbc-btn-group">
          <Stack horizontal wrap tokens={{ childrenGap: 10 }} horizontalAlign='start' verticalAlign='end'>
            <Dropdown
              defaultSelectedKey={this.state.selectedView}
              options={availableViews}
              onChange={(event, option) => handleViewChange(option.key)}
              styles={categoryAndViewDpdnStyles}
            />

            <Dropdown
              defaultSelectedKey={this.state.categorySelected}
              styles={categoryAndViewDpdnStyles}
              options={categoryOptions}
              selectedKey={this.state.categorySelected}
              onChange={this.filterBasedOnCategory}
            />
          </Stack>

        </span>
      </div>
    );
  }

  public render(): React.ReactElement<IEventCalendarProps> {
  return (<>

      <Customizer>
        <div className={styles.calendar} style={{ backgroundColor: 'white', padding: '20px', height: '700px' }}>
          <MyCalendar
            dayPropGetter={this.dayPropGetter}
            localizer={localizer}
            selectable
            events={this.state.eventData}
            startAccessor="start"
            endAccessor="end"
            eventPropGetter={this.eventStyleGetter}
            popup
            components={{
              event: this.renderEvent,
              toolbar: this.CustomToolbar
            }}
            defaultDate={moment().startOf('day').toDate()}
            date={this.state.selectedDate}
            onNavigate={this.handleSelectedDate}
            views={{
              day: false,
              week: true,
              month: true,
              agenda: AgendaView
            }}

            messages={
              {
                'today': "TODAY",
                'previous': "PREV",
                'next': "NEXT",
                'month': "MONTH",
                'week': "WEEK",
                'day': "DAY",
                'showMore': total => `+${total} more`
              }
            }

          />
        </div>
      </Customizer>
    </>
    );

  }
}