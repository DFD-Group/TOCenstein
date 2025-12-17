import * as React from 'react';
import * as ReactDom from 'react-dom';
import { Version } from '@microsoft/sp-core-library';
import {
  type IPropertyPaneConfiguration,
  PropertyPaneTextField,
  PropertyPaneCheckbox,
} from '@microsoft/sp-property-pane';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';

import ToCenstein from './components/ToCenstein';
import { IToCensteinProps } from './components/IToCensteinProps';

export interface IToCensteinWebPartProps {
  title?: string;
  showHeading1?: boolean;   // maps to H2
  showHeading2?: boolean;   // maps to H3
  showHeading3?: boolean;   // maps to H4
  
}

export default class ToCensteinWebPart extends BaseClientSideWebPart<IToCensteinWebPartProps> {

  public render(): void {
    const element: React.ReactElement<IToCensteinProps> = React.createElement(
      ToCenstein,
      {
        title: this.properties.title ?? 'TABLE OF CONTENTS',
        displayMode: this.displayMode,
        updateProperty: (value: string) => { this.properties.title = value; },

        // Mapping: H2 <- showHeading1, H3 <- showHeading2, H4 <- showHeading3
        showHeading2: !!this.properties.showHeading1,
        showHeading3: !!this.properties.showHeading2,
        showHeading4: !!this.properties.showHeading3,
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
          header: { description: 'Table of Contnet settings' },
          groups: [
            {
              groupName: 'Display',
              groupFields: [
                PropertyPaneTextField('title', { label: 'Title', placeholder: 'Съдържание' }),
                PropertyPaneCheckbox('showHeading1', { text: 'Show H2 headers' }),
                PropertyPaneCheckbox('showHeading2', { text: 'Show H3 headers' }),
                PropertyPaneCheckbox('showHeading3', { text: 'Show H4 headers' })
              ]
            }
          ]
        }
      ]
    };
  }
}
