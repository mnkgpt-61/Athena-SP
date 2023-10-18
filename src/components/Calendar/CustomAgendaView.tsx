import * as React from 'react';
import * as dates from 'date-arithmetic';
import * as PropTypes from 'prop-types';
import * as dayjs from 'dayjs';
import { useRef, useEffect } from 'react';
import getWidth from 'dom-helpers/width';
import addClass from 'dom-helpers/addClass';
import removeClass from 'dom-helpers/removeClass';
import scrollbarSize from 'dom-helpers/scrollbarSize';


function rangeFunc(start, end, unit = 'day') {
  let current = start;
  const days = [];
  while (dates.lte(current, end, unit)) {
    days.push(current);
    current = dates.add(current, 1, unit);
  }
  return days;
}

function inRange(e, start, end, accessors) {
  const eStart = dates.startOf(accessors.start(e), 'day');
  const eEnd = accessors.end(e);
  const startsBeforeEnd = dates.lte(eStart, end, 'day');
  const endsAfterStart = !dates.eq(eStart, eEnd, 'minutes')
    ? dates.gt(eEnd, start, 'minutes')
    : dates.gte(eEnd, start, 'minutes');
  return startsBeforeEnd && endsAfterStart;
}



export const AgendaView = ({ accessors, localizer, length, date, events, onDoubleClickEvent, onSelectEvent, selected, components, getters }) => {
  const headerRef = useRef(null);
  const dateColRef = useRef(null);
  const timeColRef = useRef(null);
  const contentRef = useRef(null);
  const tbodyRef = useRef(null);

  useEffect(() => {
    _adjustHeader();
  });


  const renderDay = (day, allEvents, dayKey) => {
    const { event: Event, date: AgendaDate } = components;
    allEvents = allEvents.filter((e) =>
      inRange(e, dates.startOf(day, 'day'), dates.endOf(day, 'day'), accessors)
    );

    return allEvents.map((eachEvent, idx) => {
      let title = accessors.title(eachEvent);
      let end = accessors.end(eachEvent);
      let start = accessors.start(eachEvent);
      const userProps = getters.eventProp(eachEvent, start, end);

      let dateLabel = idx === 0 && localizer.format(day, 'agendaDateFormat');
      let first =
        idx === 0 ? (
          <td rowSpan={allEvents.length} className="rbc-agenda-date-cell">
            {AgendaDate ? (
              <AgendaDate day={day} label={dateLabel} />
            ) : (
              dateLabel
            )}
          </td>
        ) : (
          false
        );
      return (
        <tr>
          {first}
          <td className="rbc-agenda-time-cell" style={{ borderLeft: '1px solid #ddd' }}>{timeRangeLabel(day, eachEvent)}</td>
          <td
            className="rbc-agenda-event-cell"
            style={userProps.style}
            onClick={(e) => onSelectEvent && onSelectEvent(eachEvent, e)}
            onDoubleClick={(e) =>
              onDoubleClickEvent && onDoubleClickEvent(eachEvent, e)
            }
          >
            {Event ? <Event event={eachEvent} title={title} /> : title}
          </td>
        </tr>

      );
    }, []);
  };

  const timeRangeLabel = (day, event) => {
    let labelClass = '',
      TimeComponent = components.time,
      label = localizer.messages.allDay;

    let enddateTime = accessors.end(event);
    let startdateTime = accessors.start(event);

    if (!accessors.allDay(event)) {
      if (localizer.eq(startdateTime, enddateTime)) {
        label = localizer.format(startdateTime, 'agendaTimeFormat');
      } else if (localizer.isSameDate(startdateTime, enddateTime)) {
        label = localizer.format({ startdateTime, enddateTime }, 'agendaTimeRangeFormat');
      } else if (localizer.isSameDate(day, startdateTime)) {
        label = localizer.format(startdateTime, 'agendaTimeFormat');
      } else if (localizer.isSameDate(day, enddateTime)) {
        label = localizer.format(enddateTime, 'agendaTimeFormat');
      }
    }

    // if (localizer.gt(day, start, 'day')) labelClass = 'rbc-continues-prior'
    // if (localizer.lt(day, end, 'day')) labelClass += ' rbc-continues-after'

    return (
      <span className={labelClass.trim()}>
        {TimeComponent ? (
          <TimeComponent event={event} day={day} label={label} />
        ) : (
          label
        )}
      </span>
    );
  };
  const _adjustHeader = () => {
    if (!tbodyRef.current) return;

    let header = headerRef.current;
    let firstRow = tbodyRef.current.firstChild;

    if (!firstRow) return;

    let isOverflowing = contentRef.current.scrollHeight >= contentRef.current.clientHeight;

    let _widths = [];
    let widths = _widths;

    _widths = [getWidth(firstRow.children[0]), getWidth(firstRow.children[1])];

    if (widths[0] !== _widths[0] || widths[1] !== _widths[1]) {
      dateColRef.current.style.width = _widths[0] + 'px';
      timeColRef.current.style.width = _widths[1] + 'px';
    }
    if (isOverflowing) {
      addClass(header, 'rbc-header-overflowing');
      header.style.marginRight = scrollbarSize() + 'px';
    } else {
      removeClass(header, 'rbc-header-overflowing');
    }
  };
  let { messages } = localizer;
  let enddate = dates.add(date, length, 'day');
  let range = rangeFunc(date, enddate, 'day');
  events = events.filter((event) => inRange(event, date, enddate, accessors));
  events.sort((a, b) => +accessors.start(a) - +accessors.start(b));

  return (<div className="rbc-agenda-view">
    {events.length !== 0 ? (
      <React.Fragment>
        <table className="rbc-agenda-table" ref={headerRef}>
          <thead>
            <tr>
              <th className="rbc-header" ref={dateColRef} >
                {messages.date}
              </th>
              <th className="rbc-header" ref={timeColRef} >
                {messages.time}
              </th>
              <th className="rbc-header">
                {messages.event}
              </th>
            </tr>
          </thead>
        </table>
        <div className="rbc-agenda-content" ref={contentRef}>
          <table className="rbc-agenda-table">
            <tbody ref={tbodyRef} >
              {range.map((day, idx) => renderDay(day, events, idx))}
            </tbody>
          </table>
        </div>
      </React.Fragment>
    ) : (
      <span className="rbc-agenda-empty">{messages.noEventsInRange}</span>
    )}
  </div>);

};

AgendaView.title = (start, { localizer }) => {
  let enddateafterMonth = dates.add(start, 1, 'month');
  return localizer.format({ start, enddateafterMonth }, 'agendaHeaderFormat');
};

AgendaView.navigate = (date, action) => {
  const sDate = dayjs(date).startOf('month').toDate();
  switch (action) {
    case 'PREV':
      return dates.add(sDate, -1, 'month');
    case 'NEXT':
      return dates.add(sDate, 1, 'month');
    default:
      return date;
  }
};

AgendaView.propTypes = {
  events: PropTypes.array,
  date: PropTypes.instanceOf(Date),
  length: PropTypes.number,
  selected: PropTypes.object,
  accessors: PropTypes.object.isRequired,
  components: PropTypes.object.isRequired,
  getters: PropTypes.object.isRequired,
  localizer: PropTypes.object.isRequired,
  onSelectEvent: PropTypes.func,
  onDoubleClickEvent: PropTypes.func,

};