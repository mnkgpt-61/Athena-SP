import * as strings from "AthenaEventsWebPartStrings";
import * as moment from "moment-timezone";
import { ActionButton, DocumentCard, DocumentCardType, FocusZone, css, DocumentCardTitle, IIconProps } from "office-ui-fabric-react";
import * as React from "react";
import { IEventCardProps } from ".";
import { DateBox, DateBoxSize } from "../DateBox";
import styles from "./EventCard.module.scss";
import { Text } from "@microsoft/sp-core-library";
import DOMPurify from 'dompurify';


/**
 * Shows an event in a document card
 */
export const EventCard = (props: IEventCardProps) => {
  const { isNarrow, themeVariant, isEditMode, event } = props;
  const { start,
    end,
    allDay,
    title,
    category,
    location,
    description
  } = event;

  let offset = moment().utcOffset();
  const eventDate: moment.Moment = moment.utc(start).utcOffset(offset);
  let dateString: string = allDay ? eventDate.format(strings.AllDayDateFormat) : eventDate.format(strings.LocalizedTimeFormat);
  var UserTimeZone = moment.tz.guess();
  var userTZName = moment.tz(UserTimeZone).zoneAbbr();
  let eventDuration=null;
  if(moment.utc(end).diff(moment.utc(start), 'hours')<24){
    if(moment.utc(end).diff(moment.utc(start), 'hours')<=1)
    eventDuration=moment.utc(end).diff(moment.utc(start), 'hours') +' hour';
    else
    eventDuration=moment.utc(end).diff(moment.utc(start), 'hours') +' hours';
  }
  else
  {
    if(moment.utc(end).diff(moment.utc(start), 'days')<=1)
    eventDuration= moment.utc(end).diff(moment.utc(start), 'days') +' day';
    else
    eventDuration= moment.utc(end).diff(moment.utc(start), 'days') +' days';
  }

  /**
   * Handle Register to event
   */
  const selectedEvent = (): void => {
    window.location.href = event.url;
  };

  const backgroundColor: string = themeVariant && (isNarrow ? themeVariant.semanticColors.bodyBackground : themeVariant.palette["primaryBackground"]);
  const textColor: string = themeVariant && backgroundColor != themeVariant.semanticColors.bodyText ?
    themeVariant.semanticColors.bodyText : themeVariant.palette["primaryText"];
  const subTextColor: string = themeVariant && themeVariant.semanticColors.bodySubtext && backgroundColor != themeVariant.semanticColors.bodySubtext ? themeVariant.semanticColors.bodySubtext : textColor;
  const addEventIcon: IIconProps = {
    iconName: 'AddEvent',
    styles: {
      root: {
        color: '#BE8484',
        fontSize: '14px',
        fontWeight: 600
      }
    }
  };
  const iconStyles = {
    width: '16px',
    height: '16px',
    marginRight: '10px',
    fontSize: 'Medium',
    fontWeight: 400,
    verticalAlign: 'sub'
  };
  if (isNarrow) {

    return (
      <div>
        <div
          className={css(styles.cardWrapper, styles.compactCard, styles.root, styles.rootIsCompact)}
          style={themeVariant && { backgroundColor: themeVariant.semanticColors.bodyBackground }}
          data-is-focusable={true}
          data-is-focus-item={true}
          role="listitem"
          aria-label={Text.format(strings.EventCardWrapperArialLabel, title, dateString)}
        >
          <DocumentCard
            className={css(styles.root, styles.rootIsActionable, styles.rootIsCompact)}
            type={DocumentCardType.compact}
            style={themeVariant && { backgroundColor: themeVariant.semanticColors.bodyBackground }}
          >
            <div>
              <DateBox
                className={styles.dateBox}
                startDate={start}
                endDate={end}
                size={DateBoxSize.Small}
                themeVariant={themeVariant}
              />
            </div>

            <div style={{ width: "228px" }}>
              <div className={styles.eventTypeNarrow}>{category}</div>
              <div className={styles.title} style={themeVariant && { color: textColor }} title={title}>{title}</div>
              <div className={styles.datetime} style={themeVariant && { color: subTextColor }}>{dateString} ({userTZName})</div>
              <div className={styles.datetime} style={themeVariant && { color: subTextColor }}>{eventDuration}</div>
            </div>
            <div>
              <ActionButton
                className={styles.regbtnCompactCard}
                style={themeVariant && { color: textColor }}
                iconProps={addEventIcon}
                ariaLabel={strings.RegisterAriaLabel}
                onClick={selectedEvent}
                title={strings.RegisterButtonLabel}
              >
              </ActionButton>
            </div>
          </DocumentCard>
        </div>
      </div>
    );
  } else {
    return (
      <div>
        <div
          className={css(styles.box)}
          style={themeVariant && { backgroundColor: themeVariant.semanticColors.bodyBackground }}
          data-is-focusable={true}
          data-is-focus-item={true}
          role="listitem"
          aria-label={Text.format(strings.EventCardWrapperArialLabel, title, `${dateString}`)}
          tabIndex={0}
        >
          <DocumentCard
            className={css(styles.root, !isEditMode && styles.rootIsActionable)}
            type={DocumentCardType.normal}
            style={themeVariant && { borderColor: themeVariant.semanticColors.bodyDivider, border: 'none' }}
          >
            <FocusZone>
              <div >
              <p className={styles.eventDatetimeDetails}></p>
              <h4 className={styles.titleDate}>{dateString}  ({userTZName})</h4>
              <p className={styles.eventTypeNarrow}>{category}</p>
                <DocumentCardTitle
                  title={title}
                  className={styles.cardheading}
                />

              </div>

              <div className={styles.detailsContainer}>
                <p className={styles.eventType}>
                  <i className="ms-Icon ms-Icon--Clock" aria-hidden="true" style={iconStyles}></i>
                  {eventDuration}
                </p>
                <p className={styles.eventLocation} title={location}>
                  <i className="ms-Icon ms-Icon--POI" aria-hidden="true" style={iconStyles}></i>
                  {location}
                </p>

              </div>
              <div className={styles.cardfooter}>
                <div className={styles.cardfooteritem}></div>
                <div className={styles.cardfooteritem}>
                  <ActionButton
                    className={styles.regbtnNormalCard}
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
      </div>
    );
  }
};