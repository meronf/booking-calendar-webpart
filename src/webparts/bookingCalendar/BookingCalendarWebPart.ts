import * as React from "react";
import * as ReactDom from "react-dom";
import { Version } from "@microsoft/sp-core-library";
import {
  type IPropertyPaneConfiguration,
  PropertyPaneTextField,
} from "@microsoft/sp-property-pane";
import { BaseClientSideWebPart } from "@microsoft/sp-webpart-base";
import { spfi, SPFx, SPFI } from "@pnp/sp";
import "@pnp/sp/webs";
import "@pnp/sp/lists";
import "@pnp/sp/items";
import {
  PropertyFieldListPicker,
  PropertyFieldListPickerOrderBy,
} from "@pnp/spfx-property-controls/lib/PropertyFieldListPicker";

import BookingCalendar from "./components/BookingCalendar";
import { IBookingCalendarProps } from "./components/IBookingCalendarProps";

export interface IBookingCalendarWebPartProps {
  roomsListId: string;
  meetingsListId: string;
  qsParamId: string;
  qsParamFirstName: string;
  qsParamLastName: string;
}

function getQueryStringValue(paramName: string): string {
  if (!paramName) return "";
  const params = new URLSearchParams(window.location.search);
  return params.get(paramName) || "";
}

export default class BookingCalendarWebPart extends BaseClientSideWebPart<IBookingCalendarWebPartProps> {
  private _sp!: SPFI;

  public render(): void {
    const { qsParamId, qsParamFirstName, qsParamLastName } = this.properties;

    const element: React.ReactElement<IBookingCalendarProps> =
      React.createElement(BookingCalendar, {
        context: this.context,
        siteUrl: this.context.pageContext.web.absoluteUrl,
        sp: this._sp,
        roomsListId: this.properties.roomsListId || "",
        meetingsListId: this.properties.meetingsListId || "",
        prefillId: getQueryStringValue(qsParamId),
        prefillFirstName: getQueryStringValue(qsParamFirstName),
        prefillLastName: getQueryStringValue(qsParamLastName),
      });
    ReactDom.render(element, this.domElement);
  }

  protected async onInit(): Promise<void> {
    await super.onInit();
    this._sp = spfi().using(SPFx(this.context));
  }

  protected onDispose(): void {
    ReactDom.unmountComponentAtNode(this.domElement);
  }

  protected get dataVersion(): Version {
    return Version.parse("1.0");
  }

  protected getPropertyPaneConfiguration(): IPropertyPaneConfiguration {
    return {
      pages: [
        {
          header: { description: "Configure the Booking Calendar web part" },
          groups: [
            {
              groupName: "Data Sources",
              groupFields: [
                PropertyFieldListPicker("roomsListId", {
                  label: "Rooms list",
                  selectedList: this.properties.roomsListId,
                  includeHidden: false,
                  orderBy: PropertyFieldListPickerOrderBy.Title,
                  disabled: false,
                  onPropertyChange: this.onPropertyPaneFieldChanged.bind(this),
                  properties: this.properties,
                  context: this.context as never,
                  key: "roomsListPickerId",
                }),
                PropertyFieldListPicker("meetingsListId", {
                  label: "Meetings list",
                  selectedList: this.properties.meetingsListId,
                  includeHidden: false,
                  orderBy: PropertyFieldListPickerOrderBy.Title,
                  disabled: false,
                  onPropertyChange: this.onPropertyPaneFieldChanged.bind(this),
                  properties: this.properties,
                  context: this.context as never,
                  key: "meetingsListPickerId",
                }),
              ],
            },
            {
              groupName: "Query String Parameters",
              groupFields: [
                PropertyPaneTextField("qsParamId", {
                  label: "ID number parameter name",
                  placeholder: "e.g. candidateId",
                  description: "Query string parameter name for the interviewee ID",
                }),
                PropertyPaneTextField("qsParamFirstName", {
                  label: "First name parameter name",
                  placeholder: "e.g. firstName",
                  description: "Query string parameter name for the interviewee first name",
                }),
                PropertyPaneTextField("qsParamLastName", {
                  label: "Last name parameter name",
                  placeholder: "e.g. lastName",
                  description: "Query string parameter name for the interviewee last name",
                }),
              ],
            },
          ],
        },
      ],
    };
  }
}
