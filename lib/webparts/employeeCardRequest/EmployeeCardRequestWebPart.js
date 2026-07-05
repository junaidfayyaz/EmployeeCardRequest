var __extends = (this && this.__extends) || (function () {
    var extendStatics = function (d, b) {
        extendStatics = Object.setPrototypeOf ||
            ({ __proto__: [] } instanceof Array && function (d, b) { d.__proto__ = b; }) ||
            function (d, b) { for (var p in b) if (Object.prototype.hasOwnProperty.call(b, p)) d[p] = b[p]; };
        return extendStatics(d, b);
    };
    return function (d, b) {
        if (typeof b !== "function" && b !== null)
            throw new TypeError("Class extends value " + String(b) + " is not a constructor or null");
        extendStatics(d, b);
        function __() { this.constructor = d; }
        d.prototype = b === null ? Object.create(b) : (__.prototype = b.prototype, new __());
    };
})();
var __awaiter = (this && this.__awaiter) || function (thisArg, _arguments, P, generator) {
    function adopt(value) { return value instanceof P ? value : new P(function (resolve) { resolve(value); }); }
    return new (P || (P = Promise))(function (resolve, reject) {
        function fulfilled(value) { try { step(generator.next(value)); } catch (e) { reject(e); } }
        function rejected(value) { try { step(generator["throw"](value)); } catch (e) { reject(e); } }
        function step(result) { result.done ? resolve(result.value) : adopt(result.value).then(fulfilled, rejected); }
        step((generator = generator.apply(thisArg, _arguments || [])).next());
    });
};
var __generator = (this && this.__generator) || function (thisArg, body) {
    var _ = { label: 0, sent: function() { if (t[0] & 1) throw t[1]; return t[1]; }, trys: [], ops: [] }, f, y, t, g;
    return g = { next: verb(0), "throw": verb(1), "return": verb(2) }, typeof Symbol === "function" && (g[Symbol.iterator] = function() { return this; }), g;
    function verb(n) { return function (v) { return step([n, v]); }; }
    function step(op) {
        if (f) throw new TypeError("Generator is already executing.");
        while (_) try {
            if (f = 1, y && (t = op[0] & 2 ? y["return"] : op[0] ? y["throw"] || ((t = y["return"]) && t.call(y), 0) : y.next) && !(t = t.call(y, op[1])).done) return t;
            if (y = 0, t) op = [op[0] & 2, t.value];
            switch (op[0]) {
                case 0: case 1: t = op; break;
                case 4: _.label++; return { value: op[1], done: false };
                case 5: _.label++; y = op[1]; op = [0]; continue;
                case 7: op = _.ops.pop(); _.trys.pop(); continue;
                default:
                    if (!(t = _.trys, t = t.length > 0 && t[t.length - 1]) && (op[0] === 6 || op[0] === 2)) { _ = 0; continue; }
                    if (op[0] === 3 && (!t || (op[1] > t[0] && op[1] < t[3]))) { _.label = op[1]; break; }
                    if (op[0] === 6 && _.label < t[1]) { _.label = t[1]; t = op; break; }
                    if (t && _.label < t[2]) { _.label = t[2]; _.ops.push(op); break; }
                    if (t[2]) _.ops.pop();
                    _.trys.pop(); continue;
            }
            op = body.call(thisArg, _);
        } catch (e) { op = [6, e]; y = 0; } finally { f = t = 0; }
        if (op[0] & 5) throw op[1]; return { value: op[0] ? op[1] : void 0, done: true };
    }
};
import * as React from 'react';
import * as ReactDom from 'react-dom';
import { PropertyPaneTextField } from '@microsoft/sp-property-pane';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';
import * as strings from 'EmployeeCardRequestWebPartStrings';
import EmployeeCardRequest from './components/EmployeeCardRequest';
import { applyDefaults } from "../../utils/defaultHelper";
import { sp } from "@pnp/sp";
var EmployeeCardRequestWebPart = /** @class */ (function (_super) {
    __extends(EmployeeCardRequestWebPart, _super);
    function EmployeeCardRequestWebPart() {
        return _super !== null && _super.apply(this, arguments) || this;
    }
    EmployeeCardRequestWebPart.prototype.render = function () {
        var element = React.createElement(EmployeeCardRequest, {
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
        });
        ReactDom.render(element, this.domElement);
    };
    EmployeeCardRequestWebPart.prototype.onInit = function () {
        return __awaiter(this, void 0, void 0, function () {
            return __generator(this, function (_a) {
                sp.setup({
                    spfxContext: this.context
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
                return [2 /*return*/, _super.prototype.onInit.call(this)];
            });
        });
    };
    EmployeeCardRequestWebPart.prototype.getPropertyPaneConfiguration = function () {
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
    };
    return EmployeeCardRequestWebPart;
}(BaseClientSideWebPart));
export default EmployeeCardRequestWebPart;
//# sourceMappingURL=EmployeeCardRequestWebPart.js.map