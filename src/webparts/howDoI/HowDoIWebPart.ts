import * as React from 'react';
import * as ReactDom from 'react-dom';
import { Version } from '@microsoft/sp-core-library';
import {
  type IPropertyPaneConfiguration,
  PropertyPaneTextField
} from '@microsoft/sp-property-pane';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';
import HowDoI from './components/HowDoI';
import { IHowDoIProps } from './components/IHowDoIProps';

export interface IHowDoIWebPartProps {
  title: string;
  context: any;
}

export default class HowDoIWebPart extends BaseClientSideWebPart<IHowDoIWebPartProps> {
  public render(): void {
    const element: React.ReactElement<IHowDoIProps> = React.createElement(
      HowDoI,
      {
        title: this.properties.title,
        context: this.context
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
          groups: [
            {
              groupFields: [
                PropertyPaneTextField('title', {
                  label: 'Webpart title'
                })
              ]
            }
          ]
        }
      ]
    };
  }
}
