import * as React from 'react';
import * as ReactDom from 'react-dom';
import { Version } from '@microsoft/sp-core-library';
import {
  type IPropertyPaneConfiguration, PropertyPaneToggle,
  PropertyPaneTextField
} from '@microsoft/sp-property-pane';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';
import { IReadonlyTheme } from '@microsoft/sp-component-base';
import * as strings from 'EmployeeCardRequestWebPartStrings';
import EmployeeCardRequest from './components/EmployeeCardRequest';
import { IServiceProps } from './components/IServiceProps';
import { applyDefaults } from "../../utils/defaultHelper";
import { sp } from "@pnp/sp";
export interface IServiceWebPartProps {
  Apilink: string;
  subscriptionId: string;
  OcpApimKey: string;
  attachmentApilink: string;
  UserRecIdApilink: string;
  Authorization: string;
  CurrentUserEmail?: string;
  paramFullNameArabic: string;
  paramQidOrPassport: string;
  paramEmployeeID: string;
  paramJobTitleArabic: string;
  paramJobTitleEnglish: string;
  paramMobileNumber: string;
  paramDepartmentEnglish: string;
  paramDepartmentArabic: string;
  paramService: string;
}
export default class EmployeeCardRequestWebPart extends BaseClientSideWebPart<IServiceWebPartProps> {
  public render(): void {
    const element: React.ReactElement<IServiceProps> = React.createElement(
      EmployeeCardRequest,
      {
        context: this.context,
        Apilink: this.properties.Apilink,
        subscriptionId: this.properties.subscriptionId,
        OcpApimKey: this.properties.OcpApimKey,
        attachmentApilink: this.properties.attachmentApilink,
        UserRecIdApilink: this.properties.UserRecIdApilink,
        Authorization: this.properties.Authorization,
        CurrentUserEmail: this.context.pageContext.user.email,
        paramFullNameArabic: this.properties.paramFullNameArabic,
        paramQidOrPassport: this.properties.paramQidOrPassport,
        paramEmployeeID: this.properties.paramEmployeeID,
        paramJobTitleArabic: this.properties.paramJobTitleArabic,
        paramJobTitleEnglish: this.properties.paramJobTitleEnglish,
        paramMobileNumber: this.properties.paramMobileNumber,
        paramDepartmentEnglish: this.properties.paramDepartmentEnglish,
        paramDepartmentArabic: this.properties.paramDepartmentArabic,
        paramService: this.properties.paramService
      }
    );
    ReactDom.render(element, this.domElement);
  }
  protected async onInit(): Promise<void> {
    sp.setup({
      spfxContext: this.context as any
    });

    applyDefaults(this.properties, {
      // API related
      Apilink: "https://mcitstgapim.mcit.gov.qa/ITSM/newIncident",
      //Apilink: "https://mcitprodapim.mcit.gov.qa/IvantiServiceRequest/new",
      attachmentApilink: "https://mcitstgapim.mcit.gov.qa/ivantitestattachment/newattachment",
      UserRecIdApilink: "https://mcitstgapim.mcit.gov.qa/ITSM/employeeByEmail",
      Authorization: "api-key 21149AFFFF0046C0BCFEDAC94D46D452",
      subscriptionId: "162D61C5A3B943EE92F8F02BE7DB372B",
      //new
      //subscriptionId: "EA2D38E732164404B892BA09C4219F39",
      OcpApimKey: "ba47658772b3473cbd9eb045e856e9fc",
      paramFullNameArabic: "par-6CAA98AE30824B79BF97EBB6544CF7FE",
      paramQidOrPassport: "par-99C2EB103AE844D6AE8CC6E41F0F4743",
      paramEmployeeID: "par-B1004B41CC3144BD91D805930481E569",
      paramJobTitleArabic: "par-13C1C32919764F0193F198EB9977E31E",
      paramJobTitleEnglish: "par-1659341F4DE1494C8D08E38B46C5FFFE",
      paramMobileNumber: "par-037C69678B324CE39352CD002A0071E0",
      paramDepartmentEnglish: "par-2A776979BF5149239440B87DBCA4DDD4",
      paramDepartmentArabic: "par-18FB1F1B11A54C0FA40F7AE0F993B0D8",
      paramService: "Report An Issue"
    });

    return super.onInit();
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
                PropertyPaneTextField('Apilink', {
                  label: "API Link",
                  value: this.properties.Apilink,
                }),
                PropertyPaneTextField('attachmentApilink', {
                  label: "Attachment API Link",
                  value: this.properties.attachmentApilink,
                }),
                PropertyPaneTextField('UserRecIdApilink', {
                  label: "User RecId API Link",
                  value: this.properties.UserRecIdApilink,
                }),
                PropertyPaneTextField('Authorization', {
                  label: "Authorization Id",
                  value: this.properties.Authorization,
                }),

                PropertyPaneTextField('subscriptionId', {
                  label: "subscription Id",
                  value: this.properties.subscriptionId,
                }),
                PropertyPaneTextField('OcpApimKey', {
                  label: "Ocp-Apim-Subscription-Key",
                  value: this.properties.OcpApimKey,
                })
              ]
            },
            {
              groupName: "Form Parameters",
              groupFields: [
                PropertyPaneTextField('paramFullNameArabic', {
                  label: "Full Name (Arabic) Parameter",
                  value: this.properties.paramFullNameArabic,
                }),
                PropertyPaneTextField('paramQidOrPassport', {
                  label: "QID/Passport Parameter",
                  value: this.properties.paramQidOrPassport,
                }),
                PropertyPaneTextField('paramEmployeeID', {
                  label: "Employee ID Parameter",
                  value: this.properties.paramEmployeeID,
                }),
                PropertyPaneTextField('paramJobTitleArabic', {
                  label: "Job Title (Arabic) Parameter",
                  value: this.properties.paramJobTitleArabic,
                }),
                PropertyPaneTextField('paramJobTitleEnglish', {
                  label: "Job Title (English) Parameter",
                  value: this.properties.paramJobTitleEnglish,
                }),
                PropertyPaneTextField('paramMobileNumber', {
                  label: "Mobile Number Parameter",
                  value: this.properties.paramMobileNumber,
                }),
                PropertyPaneTextField('paramDepartmentEnglish', {
                  label: "Department (English) Parameter",
                  value: this.properties.paramDepartmentEnglish,
                }),
                PropertyPaneTextField('paramDepartmentArabic', {
                  label: "Department (Arabic) Parameter",
                  value: this.properties.paramDepartmentArabic,
                }),
                PropertyPaneTextField('paramService', {
                  label: "Ivanti Service Name",
                  value: this.properties.paramService,
                })
              ]
            }
          ]
        }
      ]
    };
  }
}