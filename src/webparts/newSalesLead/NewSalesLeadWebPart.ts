import * as React from 'react';
import * as ReactDom from 'react-dom';
import { Version } from '@microsoft/sp-core-library';
import {
  type IPropertyPaneConfiguration,
  PropertyPaneTextField
} from '@microsoft/sp-property-pane';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';

import * as strings from 'NewSalesLeadWebPartStrings';
import NewSalesLead from './components/NewSalesLead';
import { INewSalesLeadProps } from './components/INewSalesLeadProps';
import { SPFI } from "@pnp/sp";
import "@pnp/sp/webs";
import "@pnp/sp/lists";
import "@pnp/sp/items";
import { getSP } from '../../pnpjsConfig';

export interface INewSalesLeadWebPartProps {
  description: string;
}

export default class NewSalesLeadWebPart extends BaseClientSideWebPart<INewSalesLeadWebPartProps> {

   private sp: SPFI;

  protected async onInit(): Promise<void> {


   this.sp = getSP(this.context);
    console.log("✅ SPFx Context initialized");
    console.log("🌐 Current Site URL:", this.context.pageContext.web.absoluteUrl);
    return super.onInit();

  }

  public render(): void {
       console.log("✅ Passing SPFx context to React component:", this.context);

const element: React.ReactElement<INewSalesLeadProps> = React.createElement(
    NewSalesLead,
    {
      sp: this.sp,
      context: this.context,
           onClose: () => console.log("Panel closed"),
        onLeadAdded: () => console.log("Lead added")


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
