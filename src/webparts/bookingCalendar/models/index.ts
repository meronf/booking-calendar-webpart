export interface IRoom {
  id: number;
  title: string;
  capacity: number;
  location: string;
  floor: string;
  hasProjector: boolean;
  hasVideoCall: boolean;
  color: string;
  notes: string;
}

export interface IMeeting {
  id: number;
  title: string;
  startDate: Date;
  endDate: Date;
  roomId: number;
  roomTitle: string;
  meetingType: 'Room Booking' | 'Interview';
  intervieweeId: string;
  intervieweeFirstName: string;
  intervieweeLastName: string;
  description: string;
}
