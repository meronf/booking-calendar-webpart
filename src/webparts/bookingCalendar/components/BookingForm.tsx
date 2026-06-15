import * as React from "react";
import {
  Panel,
  PanelType,
  TextField,
  Dropdown,
  ChoiceGroup,
  IChoiceGroupOption,
  IDropdownOption,
  PrimaryButton,
  DefaultButton,
  Stack,
  MessageBar,
  MessageBarType,
} from "@fluentui/react";
import { IRoom, IMeeting } from "../models";
import { SpService } from "../services/SpService";

export interface IBookingFormProps {
  isOpen: boolean;
  rooms: IRoom[];
  meeting: IMeeting | undefined;
  defaultSlot: { start: Date; end: Date; roomId: number } | undefined;
  service: SpService;
  prefillId: string;
  prefillFirstName: string;
  prefillLastName: string;
  onClose: () => void;
  onSaved: () => void;
}

interface IBookingFormState {
  meetingType: 'Room Booking' | 'Interview';
  title: string;
  roomId: number;
  startDate: string;
  startTime: string;
  endDate: string;
  endTime: string;
  intervieweeFirstName: string;
  intervieweeLastName: string;
  intervieweeId: string;
  description: string;
  saving: boolean;
  error: string | undefined;
}

const DATE_FMT = "YYYY-MM-DD";
const TIME_FMT = "HH:mm";

const MEETING_TYPE_OPTIONS: IChoiceGroupOption[] = [
  { key: 'Room Booking', text: 'Room Booking' },
  { key: 'Interview', text: 'Interview' },
];

function formatDate(d: Date, fmt: string): string {
  const pad = (n: number): string => (n < 10 ? "0" + n : String(n));
  if (fmt === DATE_FMT) {
    return `${d.getFullYear()}-${pad(d.getMonth() + 1)}-${pad(d.getDate())}`;
  }
  return `${pad(d.getHours())}:${pad(d.getMinutes())}`;
}

function parseDateTime(datePart: string, timePart: string): Date | undefined {
  const m = datePart.match(/^(\d{4})-(\d{2})-(\d{2})$/);
  const t = timePart.match(/^(\d{2}):(\d{2})$/);
  if (!m || !t) return undefined;
  return new Date(
    parseInt(m[1], 10),
    parseInt(m[2], 10) - 1,
    parseInt(m[3], 10),
    parseInt(t[1], 10),
    parseInt(t[2], 10)
  );
}

function getErrorMessage(err: unknown): string {
  if (err instanceof Error) return err.message;
  return String(err);
}

export class BookingForm extends React.Component<IBookingFormProps, IBookingFormState> {
  constructor(props: IBookingFormProps) {
    super(props);
    const { meeting, defaultSlot, rooms } = props;

    if (meeting) {
      this.state = {
        meetingType: meeting.meetingType || 'Room Booking',
        title: meeting.title,
        roomId: meeting.roomId,
        startDate: formatDate(meeting.startDate, DATE_FMT),
        startTime: formatDate(meeting.startDate, TIME_FMT),
        endDate: formatDate(meeting.endDate, DATE_FMT),
        endTime: formatDate(meeting.endDate, TIME_FMT),
        intervieweeFirstName: meeting.intervieweeFirstName,
        intervieweeLastName: meeting.intervieweeLastName,
        intervieweeId: meeting.intervieweeId,
        description: meeting.description,
        saving: false,
        error: undefined,
      };
    } else {
      const start = defaultSlot ? defaultSlot.start : new Date();
      const endDefault = new Date(start.getTime() + 60 * 60 * 1000);
      const end = defaultSlot ? defaultSlot.end : endDefault;
      const firstRoomId =
        defaultSlot && defaultSlot.roomId
          ? defaultSlot.roomId
          : rooms.length > 0
          ? rooms[0].id
          : 0;

      const hasPrefill = !!(props.prefillId && props.prefillFirstName && props.prefillLastName);
      this.state = {
        meetingType: hasPrefill ? "Interview" : "Room Booking",
        title: "",
        roomId: firstRoomId,
        startDate: formatDate(start, DATE_FMT),
        startTime: formatDate(start, TIME_FMT),
        endDate: formatDate(end, DATE_FMT),
        endTime: formatDate(end, TIME_FMT),
        intervieweeFirstName: hasPrefill ? props.prefillFirstName : "",
        intervieweeLastName: hasPrefill ? props.prefillLastName : "",
        intervieweeId: hasPrefill ? props.prefillId : "",
        description: "",
        saving: false,
        error: undefined,
      };
    }
  }

  private _getRoomOptions(): IDropdownOption[] {
    return this.props.rooms.map((r) => ({ key: r.id, text: r.title }));
  }

  private _onSave = async (): Promise<void> => {
    const {
      meetingType, title, roomId, startDate, startTime, endDate, endTime,
      intervieweeFirstName, intervieweeLastName, intervieweeId, description,
    } = this.state;

    if (!title.trim()) {
      this.setState({ error: "Meeting Title is required." });
      return;
    }
    if (!roomId) {
      this.setState({ error: "Room is required." });
      return;
    }
    if (meetingType === 'Interview') {
      if (!intervieweeFirstName.trim() || !intervieweeLastName.trim() || !intervieweeId.trim()) {
        this.setState({ error: "All interviewee fields are required for an Interview." });
        return;
      }
    }

    const startDateTime = parseDateTime(startDate, startTime);
    const endDateTime = parseDateTime(endDate, endTime);
    if (!startDateTime || !endDateTime) {
      this.setState({ error: "Please enter valid dates in YYYY-MM-DD and HH:mm format." });
      return;
    }
    if (endDateTime <= startDateTime) {
      this.setState({ error: "End time must be after start time." });
      return;
    }

    this.setState({ saving: true, error: undefined });
    try {
      const data: Partial<IMeeting> = {
        title,
        roomId,
        meetingType,
        startDate: startDateTime,
        endDate: endDateTime,
        intervieweeFirstName: meetingType === 'Interview' ? intervieweeFirstName : "",
        intervieweeLastName: meetingType === 'Interview' ? intervieweeLastName : "",
        intervieweeId: meetingType === 'Interview' ? intervieweeId : "",
        description,
      };

      if (this.props.meeting) {
        await this.props.service.updateMeeting(this.props.meeting.id, data);
      } else {
        await this.props.service.createMeeting(data);
      }
      this.props.onSaved();
    } catch (err) {
      this.setState({ saving: false, error: `Error saving: ${getErrorMessage(err)}` });
    }
  };

  private _onDelete = async (): Promise<void> => {
    if (!this.props.meeting) return;
    // eslint-disable-next-line no-alert
    if (!window.confirm("Are you sure you want to delete this meeting?")) return;
    this.setState({ saving: true, error: undefined });
    try {
      await this.props.service.deleteMeeting(this.props.meeting.id);
      this.props.onSaved();
    } catch (err) {
      this.setState({ saving: false, error: `Error deleting: ${getErrorMessage(err)}` });
    }
  };

  public render(): React.ReactElement<IBookingFormProps> {
    const { isOpen, onClose, meeting } = this.props;
    const {
      meetingType, title, roomId, startDate, startTime, endDate, endTime,
      intervieweeFirstName, intervieweeLastName, intervieweeId, description,
      saving, error,
    } = this.state;

    const isInterview = meetingType === 'Interview';

    return (
      <Panel
        isOpen={isOpen}
        type={PanelType.medium}
        onDismiss={onClose}
        headerText={meeting ? "Edit Booking" : "New Booking"}
        closeButtonAriaLabel="Close"
        isFooterAtBottom={true}
        onRenderFooterContent={() => (
          <Stack horizontal tokens={{ childrenGap: 8 }}>
            <PrimaryButton text={saving ? "Saving…" : "Save"} onClick={this._onSave} disabled={saving} />
            {meeting && (
              <DefaultButton
                text="Delete"
                onClick={this._onDelete}
                disabled={saving}
                styles={{ root: { color: "#d13438", borderColor: "#d13438" } }}
              />
            )}
            <DefaultButton text="Cancel" onClick={onClose} disabled={saving} />
          </Stack>
        )}
      >
        <Stack tokens={{ childrenGap: 12 }} styles={{ root: { padding: "16px 0" } }}>
          {error && <MessageBar messageBarType={MessageBarType.error}>{error}</MessageBar>}

          <ChoiceGroup
            label="Meeting Type"
            options={MEETING_TYPE_OPTIONS}
            selectedKey={meetingType}
            onChange={(_e, option) =>
              option && this.setState({ meetingType: option.key as 'Room Booking' | 'Interview' })
            }
            required={true}
          />

          <TextField
            label="Meeting Title"
            value={title}
            onChange={(_e, v) => this.setState({ title: v || "" })}
            required={true}
          />

          <Dropdown
            label="Room"
            options={this._getRoomOptions()}
            selectedKey={roomId}
            onChange={(_e, option) => option && this.setState({ roomId: option.key as number })}
            required={true}
          />

          <Stack horizontal tokens={{ childrenGap: 8 }}>
            <TextField
              label="Start Date"
              value={startDate}
              onChange={(_e, v) => this.setState({ startDate: v || "" })}
              placeholder="YYYY-MM-DD"
              styles={{ root: { flex: 1 } }}
            />
            <TextField
              label="Start Time"
              value={startTime}
              onChange={(_e, v) => this.setState({ startTime: v || "" })}
              placeholder="HH:mm"
              styles={{ root: { flex: 1 } }}
            />
          </Stack>

          <Stack horizontal tokens={{ childrenGap: 8 }}>
            <TextField
              label="End Date"
              value={endDate}
              onChange={(_e, v) => this.setState({ endDate: v || "" })}
              placeholder="YYYY-MM-DD"
              styles={{ root: { flex: 1 } }}
            />
            <TextField
              label="End Time"
              value={endTime}
              onChange={(_e, v) => this.setState({ endTime: v || "" })}
              placeholder="HH:mm"
              styles={{ root: { flex: 1 } }}
            />
          </Stack>

          {isInterview && (
            <>
              <TextField
                label="Interviewee First Name"
                value={intervieweeFirstName}
                onChange={(_e, v) => this.setState({ intervieweeFirstName: v || "" })}
                required={true}
              />
              <TextField
                label="Interviewee Last Name"
                value={intervieweeLastName}
                onChange={(_e, v) => this.setState({ intervieweeLastName: v || "" })}
                required={true}
              />
              <TextField
                label="Interviewee ID"
                value={intervieweeId}
                onChange={(_e, v) => this.setState({ intervieweeId: v || "" })}
                required={true}
              />
            </>
          )}

          <TextField
            label="Description"
            value={description}
            onChange={(_e, v) => this.setState({ description: v || "" })}
            multiline={true}
            rows={4}
          />
        </Stack>
      </Panel>
    );
  }
}

