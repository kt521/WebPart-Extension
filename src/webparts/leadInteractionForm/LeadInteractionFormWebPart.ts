import * as React from 'react';
import * as ReactDom from 'react-dom';
import { Version } from '@microsoft/sp-core-library';
import {
  IPropertyPaneConfiguration,
  PropertyPaneTextField
} from '@microsoft/sp-property-pane';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';

import * as strings from 'LeadInteractionFormWebPartStrings';
import  LeadInteractionForm  from './components/LeadInteractionForm';
import { ILeadInteractionFormProps } from './components/ILeadInteractionFormProps';
import { SPFI, spfi, SPFx } from "@pnp/sp";
import "@pnp/sp/webs";
import "@pnp/sp/lists";
import "@pnp/sp/items";

export interface ILeadInteractionFormWebPartProps {
  description: string;
}

export default class LeadInteractionFormWebPart extends BaseClientSideWebPart<ILeadInteractionFormWebPartProps> {

  private sp: SPFI;

  protected async onInit(): Promise<void> {
  this.sp = spfi().using(SPFx(this.context));
  return super.onInit();
}

public render(): void {
  const params = new URLSearchParams(window.location.search);
  const leadTitle  = params.get("LeadTitle") || ""; 

  const element: React.ReactElement<ILeadInteractionFormProps> = React.createElement(
    LeadInteractionForm,
    {
      sp: this.sp,
      prefillLeadTitle: leadTitle,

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
          header: { description: strings.PropertyPaneDescription },
          groups: [
            {
              groupName: strings.BasicGroupName,
              groupFields: [
                PropertyPaneTextField('description', { label: strings.DescriptionFieldLabel })
              ]
            }
          ]
        }
      ]
    };
  }
}
