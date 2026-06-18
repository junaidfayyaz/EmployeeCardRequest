import { type IPropertyPaneConfiguration } from '@microsoft/sp-property-pane';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';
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
    render(): void;
    protected onInit(): Promise<void>;
    protected getPropertyPaneConfiguration(): IPropertyPaneConfiguration;
}
//# sourceMappingURL=EmployeeCardRequestWebPart.d.ts.map