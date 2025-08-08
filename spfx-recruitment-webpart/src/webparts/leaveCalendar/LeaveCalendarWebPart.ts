import * as React from 'react';
import * as ReactDom from 'react-dom';
import { Version } from '@microsoft/sp-core-library';
import { IPropertyPaneConfiguration, PropertyPaneTextField } from '@microsoft/sp-property-pane';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';
import { IReadonlyTheme } from '@microsoft/sp-component-base';
import { AadHttpClient } from '@microsoft/sp-http';
import * as strings from 'LeaveCalendarWebPartStrings';
import LeaveCalendar from './components/LeaveCalendar';
import { ILeaveCalendarProps, ILeaveCalendarEvent, ILeaveCalendarResource } from './components/ILeaveCalendarProps';

export interface ILeaveCalendarWebPartProps {
  description: string;
}

export default class LeaveCalendarWebPart extends BaseClientSideWebPart<ILeaveCalendarWebPartProps> {
  private _events: ILeaveCalendarEvent[] = [];

  public render(): void {
    const element: React.ReactElement<ILeaveCalendarProps> = React.createElement(
      LeaveCalendar,
      {
        events: this._events,
        view: 'month'
      }
    );
    ReactDom.render(element, this.domElement);
  }

  protected async onInit(): Promise<void> {
    await this._getEnvironmentMessage().then(message => {
  // this._environmentMessage = message; // Removed unused property
    });
    await this._fetchLeaveRequests();
  }

  private async _fetchLeaveRequests(): Promise<void> {
    const dataverseUrl = 'https://orgefecd8a9.crm6.dynamics.com';
    const apiUrl = `${dataverseUrl}/api/data/v9.2/e365_leaverequests?$select=e365_name,e365_startdart,e365_enddate,e365_typeofleave,e365_leavestatus`;
    try {
      const client = await this.context.aadHttpClientFactory.getClient(dataverseUrl);
      const response = await client.get(apiUrl, AadHttpClient.configurations.v1, {
        headers: { 'Accept': 'application/json' }
      });
      if (!response.ok) {
        throw new Error(`Dataverse API error: ${response.statusText}`);
      }
      const data = await response.json();
      this._events = (data.value || []).map((item: {
        e365_name: string;
        e365_startdart: string;
        e365_enddate: string;
        e365_typeofleave?: string;
        e365_leavestatus?: string;
      }) => ({
        title: item.e365_name,
        start: item.e365_startdart ? new Date(item.e365_startdart) : undefined,
        end: item.e365_enddate ? new Date(item.e365_enddate) : undefined,
        resource: {
          typeOfLeave: item.e365_typeofleave,
          status: item.e365_leavestatus
        } as ILeaveCalendarResource
      })).filter((e: ILeaveCalendarEvent) => e.start && e.end);
      this.render();
    } catch (err) {
      // eslint-disable-next-line no-console
      console.error('Error fetching leave requests from Dataverse:', err);
      this._events = [];
      this.render();
    }
  }

  private _getEnvironmentMessage(): Promise<string> {
    if (!!this.context.sdks.microsoftTeams) { // running in Teams, office.com or Outlook
      return this.context.sdks.microsoftTeams.teamsJs.app.getContext()
        .then(context => {
          let environmentMessage: string = '';
          switch (context.app.host.name) {
            case 'Office': // running in Office
              environmentMessage = this.context.isServedFromLocalhost ? strings.AppLocalEnvironmentOffice : strings.AppOfficeEnvironment;
              break;
            case 'Outlook': // running in Outlook
              environmentMessage = this.context.isServedFromLocalhost ? strings.AppLocalEnvironmentOutlook : strings.AppOutlookEnvironment;
              break;
            case 'Teams': // running in Teams
            case 'TeamsModern':
              environmentMessage = this.context.isServedFromLocalhost ? strings.AppLocalEnvironmentTeams : strings.AppTeamsTabEnvironment;
              break;
            default:
              environmentMessage = strings.UnknownEnvironment;
          }
          return environmentMessage;
        });
    }
    return Promise.resolve(this.context.isServedFromLocalhost ? strings.AppLocalEnvironmentSharePoint : strings.AppSharePointEnvironment);
  }

  protected onThemeChanged(currentTheme: IReadonlyTheme | undefined): void {
    if (!currentTheme) {
      return;
    }
  // this._isDarkTheme = !!currentTheme.isInverted; // Removed unused property
    const { semanticColors } = currentTheme;
    if (semanticColors) {
      this.domElement.style.setProperty('--bodyText', semanticColors.bodyText || null);
      this.domElement.style.setProperty('--link', semanticColors.link || null);
      this.domElement.style.setProperty('--linkHovered', semanticColors.linkHovered || null);
    }
  }

  protected onDispose(): void {
    ReactDom.unmountComponentAtNode(this.domElement);
  }

  protected get dataVersion(): Version {
    return Version.parse('1.0');
  }

  protected getPropertyPaneConfiguration(): IPropertyPaneConfiguration {
    return {
      pages: [
        {
          header: {
            description: strings.PropertyPaneDescription
          },
          groups: [
            {
              groupName: strings.BasicGroupName,
              groupFields: [
                PropertyPaneTextField('description', {
                  label: strings.DescriptionFieldLabel
                })
              ]
            }
          ]
        }
      ]
    };
  }
}
