import { WebPartContext } from "@microsoft/sp-webpart-base";
import { SPFI } from "@pnp/sp";

export interface IBookingCalendarProps {
  context: WebPartContext;
  siteUrl: string;
  sp: SPFI;
  roomsListId: string;
  meetingsListId: string;
  prefillId: string;
  prefillFirstName: string;
  prefillLastName: string;
}
