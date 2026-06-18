import * as React from "react";
import { WebPartContext } from "@microsoft/sp-webpart-base";
import "../css/style.css";
import { IUserProfile, IServiceRequestFormData } from "../webparts/employeeCardRequest/components/IServiceProps";
export interface IRequestUIFormProps {
    context: WebPartContext;
    userprofileAD: IUserProfile;
    EmpId: string;
    onErrorRequiredFields: () => void;
    onSave: (formData: IServiceRequestFormData) => Promise<void>;
    OcpApimKey: string;
    UserRecIdApilink: string;
    Authorization: string;
    CurrentUserEmail?: string;
}
declare const EmployeeCardRequestForm: React.FC<IRequestUIFormProps>;
export default EmployeeCardRequestForm;
//# sourceMappingURL=EmployeeCardRequestForm.d.ts.map