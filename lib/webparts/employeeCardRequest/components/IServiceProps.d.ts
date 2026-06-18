export interface IServiceProps {
    context: any;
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
export interface IUserProfile {
    displayName: string;
    jobTitle: string;
    department: string;
    employeeId: string;
}
export interface IServiceRequestFormData {
    requestedBy?: string;
    requestedFor: string;
    requestedFor_Title: string;
    requestedFor_key: string;
    files?: any;
    requestedBy_key?: string;
    fullNameArabic: string;
    qidOrPassport: string;
    employeeID: string;
    jobTitleArabic: string;
    jobTitleEnglish: string;
    mobileNumber: string;
    departmentEnglish: string;
    departmentArabic: string;
}
//# sourceMappingURL=IServiceProps.d.ts.map