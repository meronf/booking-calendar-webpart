import { SPFI } from "@pnp/sp";
import "@pnp/sp/webs";
import "@pnp/sp/lists";
import "@pnp/sp/items";
import { IRoom, IMeeting } from "../models";

export class SpService {
  private _sp: SPFI;
  private _roomsListId: string;
  private _meetingsListId: string;

  constructor(sp: SPFI, roomsListId: string, meetingsListId: string) {
    this._sp = sp;
    this._roomsListId = roomsListId;
    this._meetingsListId = meetingsListId;
  }

  private get _roomsList(): ReturnType<SPFI["web"]["lists"]["getById"]> {
    return this._sp.web.lists.getById(this._roomsListId);
  }

  private get _meetingsList(): ReturnType<SPFI["web"]["lists"]["getById"]> {
    return this._sp.web.lists.getById(this._meetingsListId);
  }

  public async getRooms(): Promise<IRoom[]> {
    const items = await this._roomsList.items.select(
      "Id", "Title", "Capacity", "Location", "Floor",
      "HasProjector", "HasVideoCall", "Color", "Notes"
    )();
    // eslint-disable-next-line @typescript-eslint/no-explicit-any
    return items.map((item: any) => ({
      id: item.Id,
      title: item.Title || "",
      capacity: item.Capacity || 0,
      location: item.Location || "",
      floor: item.Floor || "",
      hasProjector: !!item.HasProjector,
      hasVideoCall: !!item.HasVideoCall,
      color: item.Color || "#2196F3",
      notes: item.Notes || "",
    }));
  }

  public async getMeetings(start: Date, end: Date): Promise<IMeeting[]> {
    const startIso = start.toISOString();
    const endIso = end.toISOString();

    const items = await this._meetingsList.items
      .select(
        "Id", "Title", "StartDate", "EndDate", "Description",
        "MeetingType", "IntervieweeID", "IntervieweeFirstName",
        "IntervieweeLastName", "Room/Id", "Room/Title"
      )
      .expand("Room")
      .filter(`StartDate ge '${startIso}' and StartDate le '${endIso}'`)();

    // eslint-disable-next-line @typescript-eslint/no-explicit-any
    return items.map((item: any) => ({
      id: item.Id,
      title: item.Title || "",
      startDate: new Date(item.StartDate),
      endDate: new Date(item.EndDate),
      roomId: item.Room ? item.Room.Id : 0,
      roomTitle: item.Room ? item.Room.Title : "",
      meetingType: (item.MeetingType as 'Room Booking' | 'Interview') || 'Room Booking',
      intervieweeId: item.IntervieweeID || "",
      intervieweeFirstName: item.IntervieweeFirstName || "",
      intervieweeLastName: item.IntervieweeLastName || "",
      description: item.Description || "",
    }));
  }

  public async createMeeting(meeting: Partial<IMeeting>): Promise<void> {
    await this._meetingsList.items.add({
      Title: meeting.title,
      StartDate: meeting.startDate ? meeting.startDate.toISOString() : null,
      EndDate: meeting.endDate ? meeting.endDate.toISOString() : null,
      Description: meeting.description,
      MeetingType: meeting.meetingType || 'Room Booking',
      IntervieweeID: meeting.intervieweeId,
      IntervieweeFirstName: meeting.intervieweeFirstName,
      IntervieweeLastName: meeting.intervieweeLastName,
      RoomId: meeting.roomId,
    });
  }

  public async updateMeeting(id: number, meeting: Partial<IMeeting>): Promise<void> {
    await this._meetingsList.items.getById(id).update({
      Title: meeting.title,
      StartDate: meeting.startDate ? meeting.startDate.toISOString() : null,
      EndDate: meeting.endDate ? meeting.endDate.toISOString() : null,
      Description: meeting.description,
      MeetingType: meeting.meetingType || 'Room Booking',
      IntervieweeID: meeting.intervieweeId,
      IntervieweeFirstName: meeting.intervieweeFirstName,
      IntervieweeLastName: meeting.intervieweeLastName,
      RoomId: meeting.roomId,
    });
  }

  public async deleteMeeting(id: number): Promise<void> {
    await this._meetingsList.items.getById(id).delete();
  }
}
