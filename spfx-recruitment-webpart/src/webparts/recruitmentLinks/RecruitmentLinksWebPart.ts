import "@pnp/sp/lists";
import "@pnp/sp/items";

import "@pnp/sp/lists";
import "@pnp/sp/items";
import * as React from 'react';
import * as ReactDom from 'react-dom';
import { Version } from '@microsoft/sp-core-library';
import {
  IPropertyPaneConfiguration,
  PropertyPaneTextField,
  PropertyPaneDropdown,
  PropertyPaneToggle
} from '@microsoft/sp-property-pane';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';
import { PropertyFieldCollectionData, CustomCollectionFieldType } from '@pnp/spfx-property-controls/lib/PropertyFieldCollectionData';
import { spfi, SPFx } from '@pnp/sp';
import "@pnp/sp/webs";
import * as strings from 'RecruitmentLinksWebPartStrings';
import RecruitmentLinks from './components/RecruitmentLinks';
import { IRecruitmentLinksProps, IRecruitmentLink } from './components/IRecruitmentLinksProps';

export interface IRecruitmentLinksWebPartProps {
  title: string;
  layout: 'compact' | 'filmstrip' | 'grid' | 'button' | 'list' | 'tiles';
  showImage: boolean;
  animation: boolean;
  showTitle: boolean;
  headingLevel: 'h2' | 'h3' | 'h4';
  links: IRecruitmentLink[];
}

export default class RecruitmentLinksWebPart extends BaseClientSideWebPart<IRecruitmentLinksWebPartProps> {
  public async onInit(): Promise<void> {
    await super.onInit();
    const sp = spfi().using(SPFx(this.context));
    if (!this.properties.links || this.properties.links.length === 0) {
      const listUrl = "https://365evergreen.sharepoint.com/sites/rectruitmentteam/Lists/RecruitmentLinks";
      try {
        // Get list title from URL
        const urlParts = listUrl.split('/');
        const listName = decodeURIComponent(urlParts[urlParts.length - 1]);
        const items = await sp.web.lists.getByTitle(listName).items.select('Title,URL')();
        this.properties.links = items.map((item: any) => ({
          title: item.Title,
          url: item.URL,
          icon: '' // Editable only in property pane
        }));
        this.render();
      } catch (e) {
        // eslint-disable-next-line no-console
        console.error('Failed to fetch links from list', e);
      }
    }
  }

  public render(): void {
    const element: React.ReactElement<IRecruitmentLinksProps> = React.createElement(
      RecruitmentLinks,
      {
        title: this.properties.title,
        layout: this.properties.layout,
        showImage: this.properties.showImage,
        animation: this.properties.animation,
        showTitle: this.properties.showTitle,
        headingLevel: this.properties.headingLevel,
        links: this.properties.links || []
      }
    );
    ReactDom.render(element, this.domElement);
  }

  protected onDispose(): void {
    ReactDom.unmountComponentAtNode(this.domElement);
  }

  protected get dataVersion(): Version {
    return Version.parse('1.0');
  }

  // eslint-disable-next-line @typescript-eslint/no-explicit-any
  protected onPropertyPaneFieldChanged(propertyPath: string, oldValue: any, newValue: any): void {
    super.onPropertyPaneFieldChanged(propertyPath, oldValue, newValue);
    if (propertyPath === 'layout' || propertyPath === 'title') {
      this.render();
    }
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
                PropertyPaneToggle('showImage', {
                  label: 'Show image in layout',
                  checked: this.properties.showImage
                }),
                PropertyPaneToggle('animation', {
                  label: 'Animation',
                  checked: this.properties.animation
                }),
                PropertyPaneToggle('showTitle', {
                  label: 'Show title',
                  checked: this.properties.showTitle
                }),
                PropertyFieldCollectionData('links', {
                  key: 'links',
                  label: 'Links (drag to reorder, edit to override title/icon)',
                  panelHeader: 'Edit Links',
                  manageBtnLabel: 'Edit Links',
                  value: this.properties.links,
                  fields: [
                    {
                      id: 'title',
                      title: 'Title',
                      type: CustomCollectionFieldType.string,
                      required: true
                    },
                    {
                      id: 'url',
                      title: 'URL',
                      type: CustomCollectionFieldType.string,
                      required: true
                    },
                    {
                      id: 'icon',
                      title: 'Icon',
                      type: CustomCollectionFieldType.string,
                      required: false
                    }
                  ],
                  disabled: false
                }),
                PropertyPaneDropdown('headingLevel', {
                  label: 'Choose title heading level',
                  options: [
                    { key: 'h2', text: 'Heading 2' },
                    { key: 'h3', text: 'Heading 3' },
                    { key: 'h4', text: 'Heading 4' }
                  ]
                })
              ]
            }
          ]
        }
      ]
    };
  }
}

