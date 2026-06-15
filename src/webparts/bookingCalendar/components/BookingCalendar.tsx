import * as React from "react";
// eslint-disable-next-line @typescript-eslint/no-require-imports
require("react-big-calendar/lib/css/react-big-calendar.css");
import { Calendar, momentLocalizer } from "react-big-calendar";
import type { View, SlotInfo } from "react-big-calendar";
import * as moment from "moment";
import styles from "./BookingCalendar.module.scss";
import type { IBookingCalendarProps } from "./IBookingCalendarProps";
import { IRoom, IMeeting } from "../models";
import { SpService } from "../services/SpService";
import { BookingForm } from "./BookingForm";
import {
  Spinner, SpinnerSize, MessageBar, MessageBarType,
  DatePicker, DayOfWeek, defaultDatePickerStrings,
} from "@fluentui/react";

const localizer = momentLocalizer(moment);

interface ICalendarEvent {
  id: number;
  title: string;
  start: Date;
  end: Date;
  resourceId: number;
  meeting: IMeeting;
}

interface IBookingCalendarState {
  rooms: IRoom[];
  events: ICalendarEvent[];
  loading: boolean;
  error: string | undefined;
  currentDate: Date;
  currentView: View;
  showForm: boolean;
  selectedMeeting: IMeeting | undefined;
  selectedSlot: { start: Date; end: Date; roomId: number } | undefined;
}

function getErrorMessage(err: unknown): string {
  if (err instanceof Error) return err.message;
  return String(err);
}

export default class BookingCalendar extends React.Component<
  IBookingCalendarProps,
  IBookingCalendarState
> {
  private _service: SpService;

  constructor(props: IBookingCalendarProps) {
    super(props);
    this._service = new SpService(props.sp, props.roomsListId, props.meetingsListId);
    this.state = {
      rooms: [],
      events: [],
      loading: true,
      error: undefined,
      currentDate: new Date(),
      currentView: "day",
      showForm: false,
      selectedMeeting: undefined,
      selectedSlot: undefined,
    };
  }

  public async componentDidUpdate(prevProps: IBookingCalendarProps): Promise<void> {
    if (
      prevProps.roomsListId !== this.props.roomsListId ||
      prevProps.meetingsListId !== this.props.meetingsListId
    ) {
      this._service = new SpService(this.props.sp, this.props.roomsListId, this.props.meetingsListId);
      await this._loadData();
    }
  }

  public async componentDidMount(): Promise<void> {
    await this._loadData();
  }

  private async _loadData(): Promise<void> {
    this.setState({ loading: true, error: undefined });
    try {
      const { currentDate, currentView } = this.state;
      const startOf = currentView === "week" ? "week" : currentView === "month" ? "month" : "day";
      const endOf   = currentView === "week" ? "week" : currentView === "month" ? "month" : "day";
      const start = moment(currentDate).startOf(startOf).toDate();
      const end   = moment(currentDate).endOf(endOf).toDate();

      const rooms = await this._service.getRooms();
      const meetings = await this._service.getMeetings(start, end);

      const events: ICalendarEvent[] = meetings.map((m) => ({
        id: m.id,
        title: m.title || `${m.intervieweeFirstName} ${m.intervieweeLastName}`.trim() || "Booking",
        start: m.startDate,
        end: m.endDate,
        resourceId: m.roomId,
        meeting: m,
      }));

      this.setState({ rooms, events, loading: false });
    } catch (err) {
      this.setState({
        loading: false,
        error: `Failed to load calendar data: ${getErrorMessage(err)}`,
      });
    }
  }

  private _onNavigate = (date: Date): void => {
    this.setState({ currentDate: date }, () => {
      this._loadData().catch(() => { /* handled inside */ });
    });
  };

  private _onView = (view: View): void => {
    this.setState({ currentView: view }, () => {
      this._loadData().catch(() => { /* handled inside */ });
    });
  };

  private _onDatePickerChange = (date: Date | null | undefined): void => {
    if (!date) return;
    this.setState({ currentDate: date }, () => {
      this._loadData().catch(() => { /* handled inside */ });
    });
  };

  private _onSelectSlot = (slotInfo: SlotInfo): void => {
    const resourceId =
      this.state.currentView === "day"
        ? ((slotInfo.resourceId as number) || 0)
        : 0;
    this.setState({
      showForm: true,
      selectedMeeting: undefined,
      selectedSlot: {
        start: slotInfo.start as Date,
        end: slotInfo.end as Date,
        roomId: resourceId,
      },
    });
  };

  private _onSelectEvent = (event: ICalendarEvent): void => {
    this.setState({
      showForm: true,
      selectedMeeting: event.meeting,
      selectedSlot: undefined,
    });
  };

  private _onCloseForm = (): void => {
    this.setState({ showForm: false, selectedMeeting: undefined, selectedSlot: undefined });
  };

  private _onSaved = (): void => {
    this.setState({ showForm: false, selectedMeeting: undefined, selectedSlot: undefined });
    this._loadData().catch(() => { /* handled inside */ });
  };

  private _eventPropGetter = (event: ICalendarEvent): { style: React.CSSProperties } => {
    const { rooms } = this.state;
    let color = "#2196F3";
    for (let i = 0; i < rooms.length; i++) {
      if (rooms[i].id === event.resourceId) {
        color = rooms[i].color || "#2196F3";
        break;
      }
    }
    return {
      style: {
        backgroundColor: color,
        borderColor: color,
        color: "#ffffff",
        borderRadius: "4px",
      },
    };
  };

  private _renderRoomLegend(rooms: IRoom[]): React.ReactElement {
    return (
      <div className={styles.roomLegend}>
        {rooms.map((room) => (
          <div key={room.id} className={styles.roomLegendItem}>
            <span
              className={styles.roomLegendDot}
              style={{ backgroundColor: room.color || "#2196F3" }}
            />
            <span className={styles.roomLegendLabel}>{room.title}</span>
          </div>
        ))}
      </div>
    );
  }

  public render(): React.ReactElement<IBookingCalendarProps> {
    const {
      rooms, events, loading, error, currentDate, currentView,
      showForm, selectedMeeting, selectedSlot,
    } = this.state;

    const isDayView = currentView === "day";

    return (
      <div className={styles.bookingCalendar}>
        {loading && (
          <div className={styles.loadingOverlay}>
            <Spinner size={SpinnerSize.large} label="Loading calendar…" />
          </div>
        )}

        {error && (
          <MessageBar messageBarType={MessageBarType.error} isMultiline={false}>
            {error}
          </MessageBar>
        )}

        {!loading && !error && (
          <>
            <div className={styles.toolbar}>
              <DatePicker
                value={currentDate}
                onSelectDate={this._onDatePickerChange}
                firstDayOfWeek={DayOfWeek.Sunday}
                strings={defaultDatePickerStrings}
                placeholder="Select a date…"
                ariaLabel="Select a date"
                styles={{ root: { width: 200 } }}
              />
            </div>

            {this._renderRoomLegend(rooms)}

            <div className={styles.calendarWrapper}>
              <Calendar
                localizer={localizer}
                events={events}
                resources={isDayView ? rooms : undefined}
                resourceIdAccessor={isDayView ? "id" : undefined}
                resourceTitleAccessor={isDayView ? "title" : undefined}
                defaultView="day"
                view={currentView}
                views={["day", "week", "month"]}
                date={currentDate}
                onNavigate={this._onNavigate}
                onView={this._onView}
                selectable={true}
                onSelectSlot={this._onSelectSlot}
                onSelectEvent={this._onSelectEvent}
                eventPropGetter={this._eventPropGetter}
                step={30}
                timeslots={2}
                min={new Date(1970, 1, 1, 8, 0, 0)}
                max={new Date(1970, 1, 1, 19, 0, 0)}
              />
            </div>
          </>
        )}

        {showForm && (
          <BookingForm
            isOpen={showForm}
            rooms={rooms}
            meeting={selectedMeeting}
            defaultSlot={selectedSlot}
            service={this._service}
            prefillId={this.props.prefillId}
            prefillFirstName={this.props.prefillFirstName}
            prefillLastName={this.props.prefillLastName}
            onClose={this._onCloseForm}
            onSaved={this._onSaved}
          />
        )}
      </div>
    );
  }
}



