import * as React from 'react';
import * as ReactDom from 'react-dom';
import { Version } from '@microsoft/sp-core-library';
import {
  IPropertyPaneConfiguration,
  PropertyPaneTextField,
  PropertyPaneDropdown
} from '@microsoft/sp-property-pane';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';
import { IReadonlyTheme } from '@microsoft/sp-component-base';
import { PropertyFieldCollectionData, CustomCollectionFieldType } from '@pnp/spfx-property-controls/lib/PropertyFieldCollectionData';
import { PropertyFieldIconPicker } from '@pnp/spfx-property-controls/lib/PropertyFieldIconPicker';

import * as strings from 'RecruitmentLinksWebPartStrings';
import RecruitmentLinks from './components/RecruitmentLinks';
import { IRecruitmentLinksProps, IRecruitmentLink } from './components/IRecruitmentLinksProps';

export interface IRecruitmentLinksWebPartProps {
  title: string;
  layout: 'compact' | 'grid';
  links: IRecruitmentLink[];
}

export default class RecruitmentLinksWebPart extends BaseClientSideWebPart<IRecruitmentLinksWebPartProps> {

  private _isDarkTheme: boolean = false;
  private _environmentMessage: string = '';

  public render(): void {
    const element: React.ReactElement<IRecruitmentLinksProps> = React.createElement(
      RecruitmentLinks,
      {
        title: this.properties.title,
        layout: this.properties.layout,
        links: this.properties.links,
        isDarkTheme: this._isDarkTheme,
        environmentMessage: this._environmentMessage,
        hasTeamsContext: !!this.context.sdks.microsoftTeams,
        userDisplayName: this.context.pageContext.user.displayName
      }
    );

    ReactDom.render(element, this.domElement);
  }

  protected onInit(): Promise<void> {
    return this._getEnvironmentMessage().then(message => {
      this._environmentMessage = message;
    });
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

    this._isDarkTheme = !!currentTheme.isInverted;
    const {
      semanticColors
    } = currentTheme;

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
                PropertyPaneTextField('title', {
                  label: 'Title'
                }),
                PropertyPaneDropdown('layout', {
                  label: 'Layout',
                  options: [
                    { key: 'compact', text: 'Compact' },
                    { key: 'grid', text: 'Grid' }
                  ]
                }),
                PropertyFieldCollectionData('links', {
                  key: 'links',
                  label: 'Links',
                  panelHeader: 'Manage Links',
                  manageBtnLabel: 'Edit Links',
                  value: this.properties.links,
                  fields: [
                    { id: 'title', title: 'Title', type: CustomCollectionFieldType.string, required: true },
                    { id: 'url', title: 'URL', type: CustomCollectionFieldType.string, required: true },
                    { id: 'icon', title: 'Icon', type: CustomCollectionFieldType.custom, onCustomRender: (field, value, onUpdate, item, itemId, onError) => {
                      return (
                        React.createElement("div", null, 
                          PropertyFieldIconPicker('icon', {
                            key: itemId,
                            label: "Icon",
                            currentIcon: value,
                            onSave: (icon: string) => { onUpdate(field.id, icon); },
                            buttonLabel: "Select Icon",
                            renderOption: "dialog",
                            properties: this.properties,
                            onPropertyChange: this.onPropertyPaneFieldChanged.bind(this),
                          })
                        )
                      );
                    }}
                  ],
                  disabled: false
                })
              ]
            }
          ]
        }
      ]
    };
  }
}
