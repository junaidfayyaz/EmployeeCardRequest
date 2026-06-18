import * as React from "react";
import { useEffect, useState } from "react";
import { MSGraphClient } from "@microsoft/sp-http";
import styles from "./Service.module.scss";
import { IServiceProps, IServiceRequestFormData } from "./IServiceProps";
import AlertModal from "../../../components/alertModal/AlertModal";
import EmployeeCardRequestForm from "../../../components/EmployeeCardRequestForm";
const isAr =
  window.location.pathname.includes("/ar/") ||
  window.location.search.includes("lang=ar");
interface IUserProfile {
  displayName: string;
  jobTitle: string;
  department: string;
  employeeId: string;
  mail: string;
}
//const rootSiteURL = window.location.protocol + "//" + window.location.hostname + "/sites/MCIT-Internal-Services";
const getUserInitials = (displayName: string): string => {
  const names = displayName.trim().split(" ");
  const initials = names.map((name) => name.charAt(0).toUpperCase()).join("");
  return initials;
};
const generateGUID = (): string => {
  return "xxxxxxxx-xxxx-4xxx-yxxx-xxxxxxxxxxxx".replace(/[xy]/g, (c) => {
    const r = (Math.random() * 16) | 0;
    const v = c === "x" ? r : (r & 0x3) | 0x8;
    return v.toString(16);
  });
};
const generateUserTitle = async (
  userProfileAD: IUserProfile | null
): Promise<string> => {
  if (!userProfileAD || !userProfileAD.displayName) {
    throw new Error("User profile information is missing.");
  }
  const userInitials = getUserInitials(userProfileAD.displayName);
  const guid = generateGUID().substring(0, 8);
  const title = `MR-${userInitials}-${guid}`;
  console.log("Generated User Title:", title);
  return title;
};
const EmployeeCardRequest: React.FC<IServiceProps> = (props) => {
  const [userProfileAD, setUserProfileAD] = useState<IUserProfile | null>(null);
  const [isLoadingUser, setIsLoadingUser] = useState<boolean>(true);
  const [showModal, setShowModal] = useState(false);
  const [modalHeading, setModalHeading] = useState("");
  const [modalMessage, setModalMessage] = useState("");
  const [alertsection, setAlertsection] = useState("");
  const [iconLoad, setIconLoad] = useState("");
  const handleShowModal = () => setShowModal(true);
  const handleCloseModal = (section: string) => {
    setShowModal(false);
    window.location.reload();
  };
  const handleCloseModal1 = (section: string) => {
    if (section === "Accepted") {
    setShowModal(false);
    window.location.reload();
    } else {
      setShowModal(false);
    }
  };

  useEffect(() => {
    (async () => {
      try {
        const client: MSGraphClient =
          await props.context.msGraphClientFactory.getClient("3");
        const userAD: any = await client
          .api("/me")
          .select(
            "displayName,jobTitle,department,employeeId,mail,onPremisesExtensionAttributes"
          )
          .get();

        const userProfile: IUserProfile = {
          displayName: userAD.displayName || "",
          jobTitle: userAD.jobTitle || "",
          department: userAD.department || "",
          mail: userAD.mail || "",
          employeeId:
            userAD?.onPremisesExtensionAttributes?.extensionAttribute15 || "",
        };
        console.log("Fetched user info from AD:", userProfile);
        setUserProfileAD(userProfile);
        setIsLoadingUser(false);
      } catch (error) {
        console.error("Error fetching user info:", error);
        setIsLoadingUser(false);
      }
    })();
  }, [props]);

  const showErrorModal = () => {
    setModalHeading("Warning");
    setModalMessage("Please fill Required fields");
    setAlertsection("rejected");
    setIconLoad("WarningSolid");
    handleShowModal();
  };

  const saveRequest = async (formData: IServiceRequestFormData) => {
    try {
      console.log(formData);
      let payload: { [key: string]: string } = {
        "ProfileLink": formData.requestedFor_key,
        "Service": props.paramService || "Employee Card Request",
        "SubmittedBy": formData.requestedBy || userProfileAD?.displayName || "",
        "Team": "ISD Service Desk",
        "Status": "Logged",
        "Subject": "Employee Card Request",
        "Symptom": "Employee Card Request for " + formData.fullNameArabic,
        "Impact": "Low",
        "Urgency": "Low"
      };
      
      payload[props.paramFullNameArabic || "par-6CAA98AE30824B79BF97EBB6544CF7FE"] = formData.fullNameArabic;
      payload[props.paramQidOrPassport || "par-99C2EB103AE844D6AE8CC6E41F0F4743"] = formData.qidOrPassport;
      payload[props.paramEmployeeID || "par-B1004B41CC3144BD91D805930481E569"] = formData.employeeID;
      payload[props.paramJobTitleArabic || "par-13C1C32919764F0193F198EB9977E31E"] = formData.jobTitleArabic;
      payload[props.paramJobTitleEnglish || "par-1659341F4DE1494C8D08E38B46C5FFFE"] = formData.jobTitleEnglish;
      payload[props.paramMobileNumber || "par-037C69678B324CE39352CD002A0071E0"] = formData.mobileNumber;
      payload[props.paramDepartmentEnglish || "par-2A776979BF5149239440B87DBCA4DDD4"] = formData.departmentEnglish;
      payload[props.paramDepartmentArabic || "par-18FB1F1B11A54C0FA40F7AE0F993B0D8"] = formData.departmentArabic;
      console.log("payload", payload);

      const response = await fetch(props.Apilink, {
        method: "POST",
        headers: {
          accept: "application/json;odata=verbose",
          "Ocp-Apim-Subscription-Key": props.OcpApimKey,
          Authorization: props.Authorization,
          Email: formData.requestedFor,
        },
        body: JSON.stringify(payload),
      });
      console.log("response", response);
      if (!response.ok) {
        const errorText = await response.text();
        throw new Error(`Request failed: ${response.status} - ${errorText}`);
      }
      if (response.ok) {
        const rawResponse = await response.text();
        const jsonStart = rawResponse.indexOf("{");
        if (jsonStart === -1) {
          throw new Error("JSON not found in response");
        }

        const jsonString = rawResponse.slice(jsonStart);
        let parsedData;
        try {
          parsedData = JSON.parse(jsonString);
        } catch (e) {
          throw new Error("Failed to parse JSON: " + e.message);
        }
        console.log("parsedData", parsedData);
        const strRequestNum = parsedData?.IncidentNumber;
        const requestRecId = parsedData?.RecId;

        console.log("requestRecId submitted Report Request:", requestRecId);
        console.log("strRequestNum submitted Report Request:", strRequestNum);
        let flag = true;
        if (formData.files.length > 0) {
          flag = false;
          formData.files.forEach(async (element) => {
            await saveRequestAttachment(
              requestRecId,
              strRequestNum,
              element,
              formData.requestedFor
            );
          });
        }

        if (flag) {
          setModalHeading(isAr ? "تمت العمليه بنجاح" : "Success");
          setModalMessage(
            isAr
              ? `تم تقديم طلبك بنجاح. رقم التعريف:${strRequestNum}`
              : `Your Request has been submitted successfully. ID:${strRequestNum}`
          );
          setAlertsection("Accepted");
          setIconLoad("SkypeCircleCheck");
          handleShowModal();
        }
      }
    } catch (error: any) {
      console.error("Error submitting Request:", error);
      setModalHeading("Error");
      setModalMessage(error.message);
      setAlertsection("rejected");
      setIconLoad("ErrorBadge");
      handleShowModal();
    }
  };

  const saveRequestAttachment = async (
    recid: string,
    requestnum: string,
    fileObj: any,
    userEmail: string
  ) => {
    try {
      console.log("[Attachment] function is called");
      const ApiformData = new FormData();
      ApiformData.append("ObjectID", recid);
      ApiformData.append("ObjectType", "Incident#");
      ApiformData.append("File", fileObj.content, fileObj.name);
      
      const apiUrl = props.attachmentApilink;
      
      const response = await fetch(apiUrl, {
        method: "POST",
        headers: {
          accept: "application/json",
          "Ocp-Apim-Subscription-Key": props.OcpApimKey,
          Authorization: props.Authorization,
          Email: userEmail,
        },
        body: ApiformData,
      });
      if (response.ok) {
        setModalHeading(isAr ? "تمت العمليه بنجاح" : "Success");
        setModalMessage(
          isAr
            ? `تم تقديم طلبك بنجاح. رقم التعريف:${requestnum}`
            : `Your Request has been submitted successfully. ID:${requestnum}`
        );
        setAlertsection("Accepted");
        setIconLoad("SkypeCircleCheck");
        handleShowModal();
      }
      if (!response.ok) {
        const errorText = await response.text();
        throw new Error(`Request failed: ${response.status} - ${errorText}`);
      }
    } catch (error: any) {
      console.error("Error submitting Attachment:", error);
      setModalHeading("Error");
      setModalMessage(error.message);
      setAlertsection("rejected");
      setIconLoad("ErrorBadge");
      handleShowModal();
    }
  };
  if (isLoadingUser) {
    return <div>Loading user information...</div>;
  }
  return (
    <>
      <EmployeeCardRequestForm
        Authorization={props.Authorization}
        OcpApimKey={props.OcpApimKey}
        UserRecIdApilink={props.UserRecIdApilink}
        context={props.context}
        userprofileAD={userProfileAD}
        EmpId={userProfileAD?.employeeId || ""}
        CurrentUserEmail={props.CurrentUserEmail || ""}
        onErrorRequiredFields={() => showErrorModal()}
        onSave={async (formData) => {
          await saveRequest(formData);
        }}
      />

      <AlertModal
        showModal={showModal}
        handleShowModal={handleShowModal}
        handleCloseModal={handleCloseModal1}
        heading={modalHeading}
        message={modalMessage}
        style={""}
        section={alertsection}
        icon={iconLoad}
        isAr={isAr}
      />
    </>
  );
};

export default EmployeeCardRequest;
