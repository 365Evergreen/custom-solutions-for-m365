import * as React from 'react';
import * as ReactDom from 'react-dom';
import { Version } from '@microsoft/sp-core-library';
import {
  IPropertyPaneConfiguration,
  PropertyPaneTextField,
  PropertyPaneDropdown
} from '@microsoft/sp-property-pane';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';

import { PropertyFieldCollectionData, CustomCollectionFieldType } from '@pnp/spfx-property-controls/lib/PropertyFieldCollectionData';

import { QuickLinks, IQuickLink, IQuickLinksProps } from './components/QuickLinks';

export interface IQuickLinksWebPartProps {
  title: string;
  layout: 'compact' | 'grid';
  links: any[]; // or IQuickLink[]
}

export default class QuickLinksWebPart extends BaseClientSideWebPart<IQuickLinksWebPartProps> {
  public render(): void {
    const links: IQuickLink[] = (this.properties.links || []) as IQuickLink[];

    const element: React.ReactElement<IQuickLinksProps> = React.createElement(
      QuickLinks,
      {
        title: this.properties.title,
        layout: this.properties.layout,
        links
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

  protected getPropertyPaneConfiguration(): IPropertyPaneConfiguration {
    return {
      pages: [
        {
          header: { description: "Configure your Quick Links" },
          groups: [
            {
              groupName: "General",
              groupFields: [
                PropertyPaneTextField('title', {
                  label: 'Web Part Title'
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
                  panelHeader: 'Manage Quick Links',
                  manageBtnLabel: 'Edit Links',
                  value: this.properties.links,
                  fields: [
                    { id: 'title', title: 'Title', type: CustomCollectionFieldType.string, required: true },
                    { id: 'url', title: 'URL', type: CustomCollectionFieldType.string, required: true },
                    { id: 'icon', title: 'Icon (e.g. fa fa-home)', type: CustomCollectionFieldType.string, required: false }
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