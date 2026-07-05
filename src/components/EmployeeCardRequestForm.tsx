import * as React from "react";
import { useState, useRef } from "react";
import {
  TextField,
  PrimaryButton,
  DefaultButton,
  Dropdown,
  IDropdownOption,
  IDropdownStyles
} from "@fluentui/react";
import { sp } from "@pnp/sp/presets/all";
import { WebPartContext } from "@microsoft/sp-webpart-base";
import "../css/style.css";
import {
  IUserProfile,
  IServiceRequestFormData,
  IServiceProps,
} from "../webparts/employeeCardRequest/components/IServiceProps";
import {
  IPeoplePickerContext,
  PeoplePicker,
  PrincipalType,
} from "@pnp/spfx-controls-react/lib/PeoplePicker";
import { Col } from "react-bootstrap";
import AlertModal from "./alertModal/AlertModal";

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
const isAr =
  window.location.pathname.includes("/ar/") ||
  window.location.search.includes("lang=ar");

const EmployeeCardRequestForm: React.FC<IRequestUIFormProps> = (props) => {
  const [formData, setFormData] = useState<IServiceRequestFormData>({
    requestedBy: props.userprofileAD?.displayName,
    requestedFor: "",
    requestedFor_Title: "",
    requestedFor_key: "",
    files: [],
    fullNameArabic: "",
    qidOrPassport: "",
    employeeID: "",
    jobTitleArabic: "",
    jobTitleEnglish: "",
    mobileNumber: "",
    departmentEnglish: "",
    departmentArabic: "",
  });
  const [uploadedFiles, setUploadedFiles] = useState<Array<{ name: string }>>(
    []
  );
  const [showErrorUpload, setShowErrorUpload] = useState("");
  const [showSubmitbtn, setShowSubmitbtn] = useState(false);
  const [errors, setErrors] = useState<{ [field: string]: string }>({});
  const inputRef = useRef<HTMLInputElement>(null);
  const fileInputRef = React.useRef<HTMLInputElement>(null);
  const [showEmptyFileModal, setShowEmptyFileModal] = useState(false);
  const [, setForceUpdater] = useState(0);

  const [departmentEnglishOptions, setDepartmentEnglishOptions] = useState<IDropdownOption[]>([]);
  const [departmentArabicOptions, setDepartmentArabicOptions] = useState<IDropdownOption[]>([]);

  const dropdownStyles: Partial<IDropdownStyles> = {
    title: {
      selectors: {
        '::after': {
          border: 'none !important',
          outline: 'none !important'
        }
      }
    },
    caretDownWrapper: {
      display: 'flex',
      alignItems: 'center',
      justifyContent: 'center',
      height: '100%',
      top: 0
    }
  };

  let fileInfo: HTMLInputElement;
  function handleInputChange(field: string, value: any) {
    setFormData((prev) => ({ ...prev, [field]: value }));
  }

  function validateForm() {
    const newErrors: { [field: string]: string } = {};
    if (!formData.requestedFor.trim())
      newErrors.requestedFor = isAr
        ? "مطلوب مطلوب"
        : "RequestedFor is required";
        
    if (!formData.requestedFor_key.trim()) {
      newErrors.requestedFor = isAr
        ? "تعذر العثور على المستخدم في النظام"
        : "User ID not found in system. Please select a valid user.";
      alert(isAr ? "تعذر العثور على المستخدم في النظام (404)" : "Error: The selected user does not exist in the ITSM Staging system (API returned 404).");
    }

    if (!formData.fullNameArabic.trim())
      newErrors.fullNameArabic = isAr ? "الاسم الكامل بالعربية مطلوب" : "Full Name In Arabic is required";
    if (!formData.qidOrPassport.trim())
      newErrors.qidOrPassport = isAr ? "رقم البطاقة الشخصية أو الجواز مطلوب" : "QID or Passport Number is required";
    if (!formData.employeeID.trim())
      newErrors.employeeID = isAr ? "رقم الموظف مطلوب" : "Employee ID is required";
    if (!formData.jobTitleArabic.trim())
      newErrors.jobTitleArabic = isAr ? "المسمى الوظيفي بالعربية مطلوب" : "Job Title in Arabic is required";
    if (!formData.jobTitleEnglish.trim())
      newErrors.jobTitleEnglish = isAr ? "المسمى الوظيفي بالإنجليزية مطلوب" : "Job Title in English is required";
    if (!formData.mobileNumber.trim())
      newErrors.mobileNumber = isAr ? "رقم الجوال مطلوب" : "Mobile Number is required";
    if (!formData.departmentEnglish.trim())
      newErrors.departmentEnglish = isAr ? "القسم بالإنجليزية مطلوب" : "Department in English is required";
    if (!formData.departmentArabic.trim())
      newErrors.departmentArabic = isAr ? "القسم بالعربية مطلوب" : "Department in Arabic is required";

    setErrors(newErrors);

    if (Object.keys(newErrors).length > 0) {
      props.onErrorRequiredFields();
      return false;
    }
    return true;
  }

  async function handleSubmit() {
    //   e.preventDefault();
    setErrors({});
    if (!validateForm()) return;
    setShowSubmitbtn(true);
    console.log("Submitted Data: ", formData);
    await props.onSave(formData);
  }
  React.useEffect(() => {
    _getUserRecId(props.CurrentUserEmail, "requestedBy_key"); 
    fetchDepartments();
  }, []);

  const fetchDepartments = async () => {
    try {
      const items = await sp.web.lists.getByTitle("EmployeeCardReqDepartment").items.select("DepartmentInEnglish", "DepartmentInArabic").get();
      const engOptions: IDropdownOption[] = items.filter(item => item.DepartmentInEnglish).map(item => ({
        key: item.DepartmentInEnglish,
        text: item.DepartmentInEnglish
      }));
      const arOptions: IDropdownOption[] = items.filter(item => item.DepartmentInArabic).map(item => ({
        key: item.DepartmentInArabic,
        text: item.DepartmentInArabic
      }));

      const uniqueEngOptions = Array.from(new Set(engOptions.map(a => a.text))).map(text => ({key: text, text: text}));
      const uniqueArOptions = Array.from(new Set(arOptions.map(a => a.text))).map(text => ({key: text, text: text}));

      setDepartmentEnglishOptions(uniqueEngOptions);
      setDepartmentArabicOptions(uniqueArOptions);
    } catch (e) {
      console.error("Error fetching departments", e);
    }
  };

  const displayName = props.userprofileAD?.displayName;

  let initials = "";
  if (displayName && displayName.trim()) {
    const parts = displayName.split(" ");
    initials = parts[0][0] + parts[parts.length - 1][0];
  } else {
    initials = "";
  }

  const peoplePickerContext: IPeoplePickerContext = {
    absoluteUrl: props.context.pageContext.web.absoluteUrl,
    msGraphClientFactory: props.context.msGraphClientFactory as any,
    spHttpClient: props.context.spHttpClient as any,
  };
  const _getPeoplePickerItems = async (
    selectedUserProfiles: any[],
    internalName: string,
    internalName_text: string,
    internalName_key: string
  ) => {
    if (selectedUserProfiles.length > 0) {
      const emails = selectedUserProfiles[0].id.split("|")[2];
      const title = selectedUserProfiles[0].text;
      const updatedErrors = { ...errors };
      if (title.trim()) {
        delete updatedErrors[internalName];
      }
      setErrors(updatedErrors);
      handleInputChange(internalName, emails);
      handleInputChange(internalName_text, title);
      _getUserRecId(emails, internalName_key);
      console.log("Selected userids:", emails);
      console.log("Selected Items:", selectedUserProfiles);
    } else {
      handleInputChange(internalName, "");
      handleInputChange(internalName_text, "");
      handleInputChange(internalName_key, "");
    }
  };
  const _getUserRecId = async (email, columnkey) => {
    try {
      console.log("_getUserRecId function is called");
      const response = await fetch(props.UserRecIdApilink, {
        method: "GET",
        headers: {
          "Ocp-Apim-Subscription-Key": props.OcpApimKey,
          Authorization: props.Authorization,
          Email: email,
        },
      });
      if (response.ok) {
        const rawResponse = await response.text();
        const jsonStart = rawResponse.indexOf("{");
        if (jsonStart === -1) {
          throw new Error("JSON not found in response");
        }

        // Step 2: Extract only the JSON string
        const jsonString = rawResponse.slice(jsonStart);

        // Step 3: Parse the JSON
        let parsedData;
        try {
          parsedData = JSON.parse(jsonString);
          console.log("requestRecId Hardware Request:", parsedData);
        } catch (e) {
          throw new Error("Failed to parse JSON: " + e.message);
        }
        let UserEmail = parsedData.value[0].PrimaryEmail;
        let RecId = parsedData.value[0].RecId;
        handleInputChange(columnkey, RecId);
      }
      if (!response.ok) {
        const errorText = await response.text();
        throw new Error(`Request failed: ${response.status} - ${errorText}`);
      }
    } catch (error: any) {
      console.error("Error getting UserRecId:", error);
    }
  };

  const updateFormData = (
    event: React.FormEvent<HTMLInputElement | HTMLTextAreaElement>,
    newValue: string | undefined,
    column: any
  ) => {
    // newValue is the updated text from the Fluent UI TextField
    const value = newValue ?? "";

    // Update formData
    setFormData((prev) => ({
      ...prev,
      [column]: value,
    }));

    // Remove the field's error if the user typed something valid
    setErrors((prevErrors) => {
      const newErrors = { ...prevErrors };
      if (newErrors[column] && value.trim() !== "") {
        delete newErrors[column];
      }
      return newErrors;
    });

    forceUpdate();
  };
  
  const onDropdownChange = (event: React.FormEvent<HTMLDivElement>, item: IDropdownOption | undefined, column: string) => {
    if (item) {
      setFormData((prev) => ({
        ...prev,
        [column]: item.key as string,
      }));
      setErrors((prevErrors) => {
        const newErrors = { ...prevErrors };
        if (newErrors[column]) {
          delete newErrors[column];
        }
        return newErrors;
      });
      forceUpdate();
    }
  };

  const forceUpdate = () => setForceUpdater((prev) => prev + 1);
  const removeAttachment = (fileName: string) => {
    // Filter out the file to remove
    const updatedFile = uploadedFiles.filter((file) => file.name !== fileName);
    if (fileInputRef.current) {
      fileInputRef.current.value = "";
    }
    // Update the state with the new list of files
    setUploadedFiles(updatedFile);
    handleInputChange("files", updatedFile);
    // Update the formData to reflect the removal
  };
  const getRandomNumber = (min: number = 1, max: number = 1000): number => {
    return Math.floor(Math.random() * (max - min + 1)) + min;
  };
  function updateFileName(file, newName) {
    // Create a new File object with the same content but with a new name
    const updatedFile = new File([file], newName, {
      type: file.type,
      lastModified: file.lastModified,
    });

    return updatedFile;
  }
  // Call the function to get a random number
  const randomNumber = getRandomNumber(1, 1000); // Default range is 1-100
  const readFile = (e: React.ChangeEvent<HTMLInputElement>, field) => {
    const requesterFileList = e.target.files;
    if (requesterFileList && requesterFileList.length > 0) {
      const file = requesterFileList[0]; // Get the selected file
      const reader = new FileReader();
      reader.onload = () => {
        const fileContent = reader.result; // Read the content of the file as a string
        // Check if the file content is empty (even whitespace should be treated as empty)
        if (fileContent === "") {
          setShowEmptyFileModal(true);
          e.target.value = ""; // Clear the file input to allow the user to select a new file
        } else {
          setShowEmptyFileModal(false);
          console.log("File content is valid:", fileContent);
          console.log("file fileInputRef", fileInputRef);
          let fileInfo = file;
          console.log("file details", file);
          const fileExtension = file.name.substring(
            file.name.lastIndexOf(".") + 1,
            file.name.length
          );
          const fileName =
            file.name
              .substring(0, file.name.lastIndexOf(".") + 1)
              .replace(/[&\/\\#~%":*. [\]!¤+`´^?<>|{}]/g, "") +
            randomNumber +
            "." +
            fileExtension;
          const updatedFile = updateFileName(file, fileName);
          const newFile = {
            name: fileName,
            content: updatedFile,
          };
          // Add the new file to the existing state of uploaded files
          setUploadedFiles((prevFiles) => {
            const updatedFiles = [...prevFiles, newFile];
            console.log("uploadedFiles file details", updatedFiles);
            // Update formData using the latest updatedFiles
            setFormData((prev) => ({ ...prev, [field]: updatedFiles }));
            return updatedFiles;
          });
          // Update progress for the newly added file
          let currentProgress = 0;
          const interval = setInterval(() => {
            if (currentProgress >= 100) {
              clearInterval(interval);
            } else {
              currentProgress += 10;
              setUploadedFiles((prevFiles) =>
                prevFiles.map((file) =>
                  file.name === newFile.name
                    ? { ...file, progress: currentProgress }
                    : file
                )
              );
            }
          }, 300);
          // Proceed with uploading the file or any other action
        }
      };

      reader.onerror = (error) => {
        alert("Error reading the file: " + error);
      };
      reader.readAsText(file); // Read the file as text (for .txt files)
    }
  };
  return (
    <div>
      {showEmptyFileModal && (
        <AlertModal
          showModal={true}
          handleShowModal={() => setShowEmptyFileModal(true)}
          handleCloseModal={() => setShowEmptyFileModal(false)}
          heading={"Warning"}
          message={"This attachment has no content"}
          style={""}
          section={"rejected"}
          icon={"WarningSolid"}
          isAr={isAr}
        />
      )}
      <div className="maincontainer">
        <div className="header-top">
          <div className="person-image">{initials}</div>
          <div>
            <div className="person-name">
              {props.userprofileAD?.displayName}
            </div>
            <div className="person-description">
              {props.userprofileAD?.jobTitle} | ID:{" "}
              {props.EmpId ? props.EmpId : "N/A"}
            </div>
          </div>
        </div>
        <div className="textContainer">
          <h2 className="form-heading">
            {isAr
              ? "يرجى تعبئة جميع الحقول المطلوبة لتسهيل اعتماد الطلب"
              : "Kindly complete the form below"}
          </h2>

          <div className="fieldContainer">
            {/* Requested By */}
            <TextField
              type="text"
              label={isAr ? "تم التقديم بواسطة" : "Submitted By"}
              className="form-text"
              readOnly
              value={props.userprofileAD?.displayName}
            />
            <div
              className={`people-picker-wrapper ${
                errors.requestedFor ? "error-border" : ""
              }`}
            >
              <PeoplePicker
                context={peoplePickerContext}
                titleText={isAr ? "متلقي الخدمة *" : "Submitted Fors *"}
                //titleText={isAr ? "متلقي الخدمة *" : "Submitted For *"}
                personSelectionLimit={1}
                groupName={""}
                groupId="dc13989d-32f7-4c11-8828-15aea8d11808"
                defaultSelectedUsers={[formData.requestedFor]}
                showtooltip={true}
                disabled={false}
                searchTextLimit={1}
                onChange={(e) => {
                  _getPeoplePickerItems(
                    e,
                    "requestedFor",
                    "requestedFor_Title",
                    "requestedFor_key"
                  );
                }}
                principalTypes={[PrincipalType.User]}
                resolveDelay={200}
              />
            </div>

            <TextField
              label={isAr ? "الاسم الكامل بالعربية *" : "Full Name In Arabic *"}
              value={formData.fullNameArabic}
              onChange={(ev, newValue) =>
                updateFormData(ev, newValue, "fullNameArabic")
              }
              className={`form-text ${errors.fullNameArabic ? "error-field" : ""}`}
            />

            <TextField
              label={isAr ? "رقم البطاقة الشخصية أو الجواز *" : "QID or Passport Number *"}
              value={formData.qidOrPassport}
              onChange={(ev, newValue) =>
                updateFormData(ev, newValue, "qidOrPassport")
              }
              className={`form-text ${errors.qidOrPassport ? "error-field" : ""}`}
            />

            <TextField
              label={isAr ? "رقم الموظف *" : "Employee ID *"}
              value={formData.employeeID}
              onChange={(ev, newValue) => {
                if (newValue === "" || /^\d+$/.test(newValue)) {
                  updateFormData(ev, newValue, "employeeID");
                }
              }}
              inputMode="numeric"
              className={`form-text ${errors.employeeID ? "error-field" : ""}`}
            />

            <TextField
              label={isAr ? "المسمى الوظيفي بالعربية *" : "Job Title in Arabic *"}
              value={formData.jobTitleArabic}
              onChange={(ev, newValue) =>
                updateFormData(ev, newValue, "jobTitleArabic")
              }
              className={`form-text ${errors.jobTitleArabic ? "error-field" : ""}`}
            />

            <TextField
              label={isAr ? "المسمى الوظيفي بالإنجليزية *" : "Job Title in English *"}
              value={formData.jobTitleEnglish}
              onChange={(ev, newValue) =>
                updateFormData(ev, newValue, "jobTitleEnglish")
              }
              className={`form-text ${errors.jobTitleEnglish ? "error-field" : ""}`}
            />

            <TextField
              label={isAr ? "رقم الجوال *" : "Mobile Number *"}
              value={formData.mobileNumber}
              onChange={(ev, newValue) => {
                if (newValue === "" || /^\d+$/.test(newValue)) {
                  updateFormData(ev, newValue, "mobileNumber");
                }
              }}
              inputMode="numeric"
              className={`form-text ${errors.mobileNumber ? "error-field" : ""}`}
            />

            <Dropdown
              label={isAr ? "القسم بالإنجليزية *" : "Department in English *"}
              selectedKey={formData.departmentEnglish}
              onChange={(ev, item) => onDropdownChange(ev, item, "departmentEnglish")}
              options={departmentEnglishOptions}
              styles={dropdownStyles}
              className={`form-text ${errors.departmentEnglish ? "error-field" : ""}`}
            />

            <Dropdown
              label={isAr ? "القسم بالعربية *" : "Department in Arabic *"}
              selectedKey={formData.departmentArabic}
              onChange={(ev, item) => onDropdownChange(ev, item, "departmentArabic")}
              options={departmentArabicOptions}
              styles={dropdownStyles}
              className={`form-text ${errors.departmentArabic ? "error-field" : ""}`}
            />
          </div>
          <Col className="mt-4">
            <div style={{ display: "flex", alignItems: "end" }}>
              <label
                className="attach_label"
                style={{
                  marginRight: "4px",
                  marginTop: "24px",
                  fontSize: "14px",
                  fontFamily: "Segoe UI",
                  color: "#555",
                  fontWeight: "600",
                  marginBottom: "11.5px",
                }}
              >
                {isAr
                  ? "يرجى إرفاق مستندات أو صور توضيحية (اختياري)"
                  : "Please attach any supporting documents or pictures (optional)."}
              </label>
            </div>

            <div className="attachment-container">
              <div className="attachment-placeholder">
                <img
                  className="attachment-icon"
                  src="data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAACgAAAAoCAYAAACM/rhtAAAACXBIWXMAAAsTAAALEwEAmpwYAAAAAXNSR0IArs4c6QAAAARnQU1BAACxjwv8YQUAAAKoSURBVHgB7ZnbjdpAFIaPDYLX7WDdQUBcJJ4CFWRTQUgHbAVABbAVQCpIOljyhIS4leAO4rwB4pL/sMcbxxdij8dWFO0vjcY7c8Z8mjOeOXPWoAgtFotKsVgc4bGCckfpZO/3+06r1bIpoYywxuVy+WCa5kTAHJSfpK57qZUgA4Cbzca6XC7PeOT6CaCDarXqkKLW67WdBtL0N5zP567ATWu1Wi8NnE9bfm+5XH7GJMReMgFAwzDeXztM8wtpFN7bIYFkD8WFNKM6drudTRrFnhBIG6USF9KkHBUC+fVvY3IFZAHS9kC2V6vV5JZ9boDz+dxyn72QqLu3IDMHhBu/cV0qlfre9hDIUdj4ImUs7AZjQH5gCOyJbXpx7VVof7VDfw+QDra24R/jKWN5Zuo7ioXS9hWLfkN2/eMzn0EWQzKMbCuVMBs5vQLSCggX9VDdw02PYf1yKs3C+uD+sGZ9LgZcHy4ayVqakCZpARS4gfu3fJV90qDUgD44N7DgE2OgAzIVIOLGTy4cFvlnkrjxeDx2dEEqA0pQOxW4R3wYU7ev2WxuT6fTR34WyB4pSgmQrwMScTPcEHBjv02j0ZjJrDLkiGebFKQEWCgUHlDdCdwgyo5nlWeXXiCrpCAlQIbiH7wF57Ed80nCVwdSkPJGjU13m8B2RorKPR5MqjfAtPrnAXWHWz9QLqRRWgElMNUqrYAasxCv+r/WoBz67yiFcPRt6/X6U1z7RIBYY3zgVyiF8A4bVWaAHEJZlE6xj0hWIkC5ndmUo8I+kmtUjPSvRTkJ11F32QR2gQAgFvGMa8R8Wi49cYTf7EkdcH8AUMJ4myTzxNEzZSROKElOhj8+53A4DP02oUl0b56a8pHDFy2+y/g7jKgRAjkgPf+GiBRnvzBz46jE+i8JiDR7F2tlUAAAAABJRU5ErkJggg=="
                  alt="Attachment Icon"
                />
                {isAr
                  ? "يرجى إرفاق مستندات أو صور توضيحية (اختياري)"
                  : "Please attach any supporting documents or pictures (optional)"}

                <input
                  type="file"
                  ref={fileInputRef}
                  multiple={true}
                  onChange={(e) => {
                    readFile(e, "files");
                  }}
                />
              </div>
              <span style={{ color: "red" }}>
                {errors.files || showErrorUpload}
              </span>
            </div>

            {uploadedFiles.map((file, index) => (
              <div key={index}>
                <div className="uploadeditems">
                  <strong>{file.name}</strong>
                  <div className="progresscontainer">
                    <div
                      className="progressbar"
                      id="progressbar"
                      style={{ width: `${file["progress"]}%` }} // Each file has its own progress
                    ></div>
                  </div>
                  <div
                    className="cancelbtn"
                    onClick={() => {
                      removeAttachment(file.name); // Pass the file name to remove it
                    }}
                  >
                    X
                  </div>
                </div>
              </div>
            ))}
            {/* <p style={{ color: "gray" }}>
                  {!isAr
                    ? "# You can upload up to 10 documents or images."
                    : "يمكنك تحميل ما يصل إلى 10 مستندات أو صور."}
                </p> */}
          </Col>
          <div className="buttonContainer">
            <PrimaryButton
              disabled={showSubmitbtn}
              onClick={() => {
                handleSubmit();
              }}
              styles={{ root: { fontSize: "20px" } }}
              text={isAr ? "تقديم" : "Submit"}
              className="submit-formbtn"
            />
            <DefaultButton
              text={isAr ? "مسح" : "Clear"}
              className="cancel-formbtn"
              onClick={() => {
                setFormData({
                  requestedFor: "",
                  requestedFor_Title: "",
                  requestedFor_key: "",
                  files: [],
                  fullNameArabic: "",
                  qidOrPassport: "",
                  employeeID: "",
                  jobTitleArabic: "",
                  jobTitleEnglish: "",
                  mobileNumber: "",
                  departmentEnglish: "",
                  departmentArabic: "",
                });
                setUploadedFiles([]);
                setShowErrorUpload("");
                setErrors({});
                if (inputRef.current) inputRef.current.value = "";
                fileInfo = null;
              }}
            />
          </div>
        </div>
      </div>
    </div>
  );
};

export default EmployeeCardRequestForm;
