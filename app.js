const STORAGE = {
  appRevision: "apps-dashboard-asset-revision"
};

const attendanceTabSpreadsheetNames = new Set([
  "mainfile",
  "coordinatorsalesmarketing",
  "fgfgsandovaltransport",
  "flormpreweighingpmwashing",
  "wipcompliance",
  "crosstraineerelievergenworkerrelieverflo",
]);

const APP_UPDATE_ASSETS = [
  "./index.html",
  "./app.js?v=pwa-v495",
  "./styles.css?v=pwa-v476",
  "./login-background.svg",
  "./login.html",
  "./login.js?v=login-v10",
  "./admin.html",
  "./admin.js?v=admin-v23",
  "./supabase-config.js",
  "./supabase-client.js",
  "./auth-guard.js",
  "./pwa.js",
  "./service-worker.js",
  "./manifest.webmanifest",
  "./privacy.html",
  "./icons/mama-sita-192.png",
  "./icons/mama-sita-512.png",
  "./icons/madam-192.png",
  "./icons/madam-512.png"
];

const MIKA_XLSX_CDN_URL =
  "https://cdn.sheetjs.com/xlsx-0.20.3/package/dist/xlsx.full.min.js";
const MIKA_XLSX_INTEGRITY =
  "sha384-EnyY0/GSHQGSxSgMwaIPzSESbqoOLSexfnSMN2AP+39Ckmn92stwABZynq1JyzdT";
const MAX_MIKA_UPLOAD_FILE_BYTES = 10 * 1024 * 1024;
const MAX_TARDINESS_UPLOAD_ROWS = 500;
let mikaXlsxLibraryPromise = null;
const ABSENT_ATTENDANCE_HEADERS = [
  "MONTH",
  "WEEK",
  "DATE",
  "EMPCODE",
  "FULL NAME",
  "SECTION-BLDG",
  "POSITION",
  "OCCURRENCE",
];
const ABSENT_DETAIL_FIELDS = [
  { field: "relievers", label: "RELIEVERS", type: "text" },
  { field: "specificreasonofabsent", label: "SPECIFIC REASON OF ABSENT", type: "textarea" },
  { field: "typeofleave", label: "TYPE OF LEAVE", type: "leaveType" },
  {
    field: "withinformtocoordinator",
    label: "WITH INFORM TO COOR",
    type: "yesNo",
  },
  {
    field: "withleaveform",
    label: "WITH LEAVE FORM (YES OR NO)",
    type: "yesNo",
  },
  { field: "remarks", label: "REMARKS", type: "textarea" },
  {
    field: "transfertoidr",
    label: "TRANSFER TO IDR (YES OR NO)",
    type: "yesNo",
  },
];
const ABSENT_LEAVE_TYPE_OPTIONS = [
  "EMERGENCY LEAVE",
  "PERSONAL LEAVE/AUTHORIZED",
  "SICK LEAVE",
  "OTHER/SUSPENDED",
  "PENDING/REPEAT APE",
];
const ABSENT_YES_NO_OPTIONS = ["YES", "NO"];

const EMPLOYEE_SUMMARY_HEADERS = ["NO", "EMPCODE", "FULL NAME", "AREA ASSIGNMENT/SECTION", "POSITION"];
const MIKA_TABLE_COLUMNS = [
  {
    label: "EMPLOC",
    aliases: [
      "EMPLOC",
      "EMP LOC",
      "EMPLOYEE LOCATION",
      "EMPLOYEE NO.",
      "EMPLOYEE NO",
      "EMPLOYEE NUMBER",
      "EMP NO.",
      "EMP NO",
      "EMPCODE",
      "EMPLOYEE CODE",
      "EMPLOYEE ID",
    ],
  },
  {
    label: "FULL NAME",
    aliases: ["FULL NAME", "FULLNAME", "EMPLOYEE NAME", "NAME"],
  },
];
const DASHBOARD_MONTH_FORMATTER = new Intl.DateTimeFormat("en-US", {
  month: "long",
  timeZone: "UTC"
});
const DASHBOARD_MONTH_NAMES = [
  "january", "february", "march", "april", "may", "june",
  "july", "august", "september", "october", "november", "december"
];
const MOM_EDITABLE_HEADERS = [
  "DATE/WEEK",
  "CONCERN",
  "ACTION",
  "RESPONSIBLE",
  "DATE OF IMPLEMENTATION",
  "STATUS REMARKS"
];
const MOM_STATUS_OPTIONS = ["PENDING", "ONGOING", "DONE"];
const MASTERLIST_SUMMARY_COLUMNS = [
  { label: "NO", aliases: ["NO", "NUMBER", "SERIAL NO"] },
  { label: "EMPCODE", aliases: ["EMPCODE", "EMPLOYEE CODE", "EMP CODE"] },
  { label: "FULL NAME", aliases: ["FULL NAME", "EMPLOYEE NAME", "NAME"] },
  { label: "AREA", aliases: ["AREA", "AREA ASSIGNMENT/SECTION", "AREA ASSIGNMENT", "SECTION"] },
  { label: "POSITION", aliases: ["POSITION"] },
  { label: "DATE HIRED", aliases: ["DATE HIRED", "DATE OF HIRE", "HIRING DATE"] },
  { label: "EMP STATUS", aliases: ["EMP STATUS", "EMPLOYEE STATUS", "EMPLOYMENT STATUS"] }
];
const MASTERLIST_READ_ONLY_EDIT_FIELDS = [
  "AGING",
  "TENURE",
  "MIKA STATUS",
  "G_TYPE",
  "AGE",
  "MONTH OF LAST DAY",
];
const MASTERLIST_NEW_ENTRY_FIELDS = [
  { label: "EMPCODE", aliases: ["empcode"] },
  { label: "FULL NAME", aliases: ["fullname"] },
  { label: "CLIENT DEPLOYMENT", aliases: ["clientdeployment"] },
  { label: "PLANT/WAREHOUSE LOCATION", aliases: ["plantwarehouselocation"] },
  { label: "DEPARTMENT", aliases: ["department"] },
  { label: "AREA", aliases: ["area", "areaassignmentsection", "areaassignment", "section"] },
  { label: "POSITION", aliases: ["position"] },
  { label: "DATE OF INTERNAL ORIENTATION", aliases: ["dateofinternalorientation"] },
  { label: "DATE OF PRE-EMPLOYMENT ORIENTATION", aliases: ["dateofpreemploymentorientation"] },
  { label: "DATE HIRED", aliases: ["datehired", "dateofhire", "hiringdate"] },
  { label: "EMP STATUS", aliases: ["empstatus", "employeestatus", "employmentstatus"] },
];
const MANNING_NEW_ENTRY_FIELDS = [
  { label: "EMPCODE", field: "empcode", aliases: ["empcode", "employeecode"] },
  { label: "FULL NAME", field: "fullname", aliases: ["fullname", "employeename", "name"] },
  { label: "STATUS", field: "status", aliases: ["status"] },
  { label: "POSTING/NON-POSTING", field: "posting", aliases: ["postingnonposting", "posting"] },
  { label: "LAST DAY", field: "lastday", aliases: ["lastday"] },
  { label: "COOR REMARKS", field: "coorremarks", aliases: ["coorremarks"] },
  { label: "AREA ASSIGNMENT/SECTION", field: "areaassignmentsection", aliases: ["areaassignmentsection", "areaassignment", "section", "area"] },
  { label: "POSITION", field: "position", aliases: ["position"] },
  { label: "DATE OF INTERNAL ORIENTATION", field: "dateofinternalorientation", aliases: ["dateofinternalorientation"] },
  { label: "DATE OF PRE-EMPLOYMENT ORIENTATION", field: "dateofpreemploymentorientation", aliases: ["dateofpreemploymentorientation"] },
  { label: "DATE HIRED", field: "datehired", aliases: ["datehired", "dateofhire", "hiringdate"] },
  { label: "EMP STATUS", field: "empstatus", aliases: ["empstatus", "employeestatus", "employmentstatus"] },
  { label: "CONTACT NUMBER", field: "contactnumber", aliases: ["contactnumber"] },
  { label: "SEX", field: "sex", aliases: ["sex"] },
  { label: "CIVILSTAT", field: "civilstat", aliases: ["civilstat"] },
  { label: "COMPLETE ADDRESS", field: "completeaddress", aliases: ["completeaddress"] },
];
const MANNING_EMP_STATUS_OPTIONS = [
  "REGULAR",
  "PROBATIONARY",
  "RELIEVER",
  "CROSS TRAINEE",
];
const MANNING_SEX_OPTIONS = ["MALE", "FEMALE"];
const MANNING_CIVIL_STATUS_OPTIONS = ["MARRIED", "SINGLE"];
const MANNING_DATE_FIELDS = new Set([
  "lastday",
  "dateofinternalorientation",
  "dateofpreemploymentorientation",
  "datehired",
]);
const MASTERLIST_EMP_STATUS_OPTIONS = [
  "PROBATIONARY",
  "REGULAR",
  "CONTRACTUAL",
  "RELIEVER",
  "SEASONAL",
  "ON-CALL",
  "PROJECT-BASED",
  "CROSS TRAINEE",
  "MARKETING EVENT",
  "SALES",
];
const MASTERLIST_RECORD_STATUS_OPTIONS = ["ACTIVE", "SEPARATED"];
const MASTERLIST_RECORD_STATUS_FIELDS = new Set(["status"]);
const LEAVE_MONITORING_STATUS_OPTIONS = [
  "APPROVED",
  "PENDING",
  "DISAPPROVED",
  "CANCELLED",
];
const LEAVE_TYPE_OPTIONS = [
  "Vacation Leave (VL)",
  "Sick Leave (SL)",
  "Paternity Leave (PL)",
  "Emergency Leave (EL)",
  "Funeral Leave (FL)",
  "Maternity Leave (ML)",
  "Other Leave (OL)",
];
const LEAVE_APPROVER_OPTIONS = [
  "Ms. Janette",
  "Mr. Jandel",
  "Ms. Tere",
  "Ms. Cecille",
];
const LEAVE_MONITORING_FIELDS = [
  { field: "empcode", label: "EMPCODE", type: "text", required: true },
  { field: "fullname", label: "FULLNAME", type: "text", required: true, readOnly: true },
  { field: "leavetype", label: "LEAVE TYPE", type: "select", required: true },
  { field: "relieverby", label: "RELIEVER BY", type: "text" },
  {
    field: "ifotherleavepleasespecify",
    label: "IF OTHER LEAVE PLEASE SPECIFY",
    type: "textarea",
  },
  { field: "datefiled", label: "DATE FILED", type: "date", required: true },
  { field: "leavestart", label: "LEAVE START", type: "date", required: true },
  { field: "leaveend", label: "LEAVE END", type: "date", required: true },
  {
    field: "approvebyint",
    label: "APPROVE BY (INT)",
    type: "select",
    required: true,
  },
  { field: "status", label: "STATUS", type: "select", required: true },
  { field: "remarks", label: "REMARKS", type: "textarea" },
];
const LEAVE_MONITORING_ADMIN_FIELDS = new Set(["approvebyint", "status"]);
const MASTERLIST_EDIT_FIELDS = [
  ["DEPARTMENT"],
  ["AREA", "AREA ASSIGNMENT/SECTION", "AREA ASSIGNMENT", "SECTION"],
  ["POSITION"],
  ["DATE OF INTERNAL ORIENTATION"],
  ["DATE OF PRE-EMPLOYMENT ORIENTATION"],
  ["DATE HIRED", "DATE OF HIRE", "HIRING DATE"],
  ["EMP STATUS", "EMPLOYEE STATUS", "EMPLOYMENT STATUS"],
  ["STATUS"],
  ["DATE OF INTERNAL REFRESHER (1ST) INCLUDE MMC TRAINING (OSH, BCR,GMP, BFS,WM,HM & ALLERGEN)"],
  ["DATE OF INTERNAL REFRESHER (2ND) INCLUDE MMC TRAINING"],
  ["DATE OF MMC REFRESHER (1ST)"],
  ["DATE OF MMC REFRESHER (2ND)"],
  ["MONTH OF HIRED"],
  ["D_REG"],
  ["CONTACT NUMBER"],
  ["D_BIRTH"],
  ["SEX"],
  ["CIVILSTAT"],
  ["COMPLETE ADDRESS"],
  ["MUNICIPALITY"],
  ["RATE"],
];
const MASTERLIST_INACTIVE_EDIT_FIELDS = [
  { label: "LAST DAY", aliases: ["lastday"] },
  { label: "REASON", aliases: ["reason"] },
  { label: "REASON DETAILED", aliases: ["reasondetailed"] },
  { label: "DOCUMENT STATUS", aliases: ["documentstatus"] },
  { label: "LACKING", aliases: ["lacking"] },
  { label: "CLEARANCE SUBMITTED DATE", aliases: ["clearancesubmitteddate"] },
  { label: "WITH HOLD LAST SALARY AMOUNT", aliases: ["withholdlastsalaryamount"] },
  { label: "CUT OFF HOLD", aliases: ["cutoffhold"] },
];
function uniqueMasterlistOptions(values) {
  const options = new Map();
  values.forEach((value) => {
    const option = value.trim().replace(/\s+/g, " ").toUpperCase();
    if (option && !options.has(option)) options.set(option, option);
  });
  return [...options.values()];
}

const MASTERLIST_AREA_OPTIONS = uniqueMasterlistOptions([
  "Transport",
  "WIP",
  "PM",
  "FG",
  "FLO SANDOVAL",
  "FLO",
  "FG SANDOVAL",
  "FLO MARIWASA",
  "COMPLIANCE",
  "COMPLIANCE - CROSS TRAINEE",
  "WASHING AREA",
  "PM - MARIWASA",
  "PM - SANDOVAL",
  "RAW MAT",
  "SALES & MARKETING",
  "PRE-WEIGHING",
  "RELIEVER",
  "Coordinator",
  "FLO - RELIEVER",
  "WIP - CROSS TRAINEE",
  "WIP - SEASONAL",
  "PM - CROSS TRAINEE",
  "COMPLIANCE - RELIEVER",
  "TRANSPORT",
  "SANDOVAL",
  "PRODUCTION",
  "BOZZAR 3 ",
  "FR1",
  "STE",
  "RM",
  "MANNUAL PACKAGING",
  "DRIVER REG",
  "HR COORDINATOR",
  "BOZZAR 2",
  "LOGISTIC",
  "BOZZAR 2 ",
  "COOR",
  "RELIEVER/  SANDOVAL",
  "TRAINEE",
  "COORDINATOR",
  "OFFICE",
  "FG-SANDOVAL",
  "FLO JENNYS",
]);
const MASTERLIST_POSITION_OPTIONS = uniqueMasterlistOptions([
  "HELPER",
  "MACHINE OPERATOR",
  "STOCKMAN",
  "STOCKMAN/CHECKER",
  "FORKLIFT OPERATOR",
  "SHIFT RECIEVER/ ORACLE ENCODER",
  "PICKER",
  "COMPLIANCE",
  "MACHINE OPERATOR",
  "CROSS TRAINEE - COMPLIANCE",
  "MACHINE LABELING",
  "LAY OUTING",
  "GALLON STICKERING",
  "10 WHEELER DRIVER",
  "UTILITY",
  "MIPS SYSTEM ENCODER",
  "SHIFT RECIEVER TL/ ORACLE ENCODER",
  "SHRINK WRAPPING M.O",
  "EMPLOYEES SELLING",
  "ONLINE SELLING",
  "RECEIVER",
  "PALLET & CONTAINER CLEANER",
  "ADMIN ENCODER",
  "TEAM LEADER LABEL SAUCES",
  "SHIFT TEAM LEADER",
  "TL - Forklift Operator",
  "HYBRID FORKLIFT OPS/LINE LEADER",
  "STICKERING TEAM LEADER",
  "TEAM LEADER MARIWASA",
  "TEAM LEADER SHRINK WRAPPE",
  "FORKLIFT OPERATOR RM",
  "FG QC",
  "UTILITY COLD STORAGED",
  "Inventory Asst./ADMIN",
  "TEAM LEADER STOCKMAN",
  "STICKERING SAUCES",
  "PILER",
  "Receiver/Assigned at Sandoval",
  "STICKERING MIXES TEAM LEADER",
  "STICKERING",
  "HAPA MACHINE OPERATOR",
  "TEAM LEADER",
  "SHIFT TEAM LEADER/ RECEIVER",
  "MIP ENCODER/ ONLINE SELLING",
  "PRINTING",
  "MANUAL LABELING",
  "MARKETING HELPER",
  "Q.C TAPING",
  "Runner/Encoder",
  "LIQUID PREP.",
  "RE Q.C",
  "SALES COORDINATOR",
  "GEN WORKER - RELIEVER",
  "REGULAR DRIVER",
  "ENCODER",
  "POS OPERATOR",
  "SHIPPING MARKS",
  "Coordinator",
  "General Worker",
  "RELIEVER/BUFFER - FORKLIFT OPTR",
  "ENCODER/STOCKMAN",
  "ISSUANCE",
  "Re-QC Stockman",
  "CROSS TRAINEE - RE-QC",
  "COORDINATOR",
  "STOCKMAN/RECEIVING ISSUANCE ASST.",
  "SHRINK WRAPPING",
  "WASHER",
  "CROSS TRAINEE - POS",
  "QC",
  " SEASONAL - STICKERING MIXES ",
  "CROSS TRAINEE - STOCKMAN",
  "LOCAL SALES COORDINATOR",
  "RECEIVER ENCODER",
  "Re-QC",
  "CROSS TRAINEE - STICKERING",
  "TL SAUCES",
  "RE QC",
  "MANUAL LABELLING",
  "RELIEVER",
  "HR COORDINATOR",
  "TAPER",
  "PRINTING LABEL",
  "QCC",
  "ROVING",
  "TRAINEE MACHINE OPERATOR",
  "Trainee Qc",
  "WASHING AREA",
  "ASST. MACHINE OPERATOR",
  "TRAINEE TAPER",
  "RM ENCODER",
  "TRAINEE STL",
  "TRANIEE QCC",
  "DRIVER 10W",
  "STL",
  "TRAINEE QCC",
  "PRINTING   ",
  "LIQUID PREPARATION",
  "STICKERING MIXES",
  " TRAINEE SHIFT TEAM LEADER",
  "GALLONS",
  "STOCKMAN/FLO",
  "STOCKMAN COLLATERAL",
  "POS PRINTING",
  "TL",
  "POS",
  "LOGISTIC CREW",
  "POS Printing",
  "Forklift Operator",
  "Forklift Operator LL",
  "OUTPUT ENCODER",
  "FORLIFT OPS",
  "MACHINE PRINTING",
  "Stickering Sauces",
  "Stockman",
  "Q.C PRINTING",
  "TL/ADMIN",
  "Gen Worker",
  "Stickering Mixes",
  "PRINTING MACHINE Q.C",
  "COLD STORAGE UTILITY",
  "Stockman Team Leader",
  "ADMIN",
  "COLD STORAGE STOCKMAN",
  "FORKLIFT OPERATOR - BUFFER",
  "MACHINE PRINTING Q.C",
  "Labeling Line Leader",
  "PALLET CONTAINER CLEANER",
  "RELIEVER - ENCODER",
  "Machine Printing Operator",
  "ASST. ISSUANCE",
  "INVENTORY/STOCKMAN",
  "HELPER LOADING AREA",
  "TL STICKERING SAUCES",
  "RECEIVING ISSUANCE ASST.",
]);
const SIL_SPREADSHEET_NAME = "GREAT SOLOMON_MASTERLIST_2026";
const SIL_SHEET_NAME = "MASTERLIST 2026*";
const MEMBER_REPORT_SPREADSHEET_NAME = "GREAT SOLOMON_MASTERLIST_2026";
const MASTERLIST_STATUS_COLUMN_INDEX = 42;
const REPORT_DATE_COLUMN_START_INDEX = 6;
const REPORT_DATE_COLUMN_END_INDEX = 377;
const MEMBER_REPORT_SEPARATED_SHEET_NAME = "SEPARATED*";
const ATTENDANCE_MAX_COLUMN_INDEX = 701;
const ATTENDANCE_DATE_COLUMN_START_INDEX = 23;
const ATTENDANCE_GROUPED_DATE_COLUMN_START_INDEX = 22;
const ATTENDANCE_MASTERLIST_COLUMNS = [
  { label: "EMPCODE", aliases: ["EMPCODE", "EMPLOC", "EMPLOYEE CODE", "EMP CODE"] },
  { label: "FULL NAME", aliases: ["FULL NAME", "EMPLOYEE NAME", "NAME"] },
  { label: "POSITION", aliases: ["POSITION"] },
  { label: "AREA", aliases: ["AREA ASSIGNMENT/SECTION", "AREA ASSIGNMENT", "SECTION", "AREA"] },
  { label: "SHIFT", aliases: ["SHIFT"] }
];
const ATTENDANCE_CROSS_TRAINING_FIELDS = [
  { field: "shift", label: "SHIFT", offset: 0 },
  { field: "astat", label: "A.STAT", offset: 1 },
  { field: "areaofcrosstrain", label: "AREA OF CROSS TRAIN", offset: 2 },
  { field: "remarks", label: "REMARKS", offset: 3 },
];
const ATTENDANCE_MANNING_FIELDS = [
  { field: "shift", label: "SHIFT", offset: 0 },
  { field: "astat", label: "A.STAT", offset: 1 },
];
const ATTENDANCE_MANNING_SHIFT_ONLY_FIELDS = [
  { field: "shift", label: "SHIFT", offset: 0 },
];
const ATTENDANCE_MANNING_STATUS_ONLY_FIELDS = [
  { field: "astat", label: "A.STAT", offset: 0 },
];
const MANNING_SPECIAL_SECTION_KEYS = new Set([
  "compliancereliever",
  "relievergenworker",
  "crosstraineepm",
]);
const MANNING_SECTION_SUMMARY_MAIN_SHEET = "CONSOLIDATED";
const MANNING_SECTION_SUMMARY_SPECIAL_SHEET =
  "CROSSTRAINEE / RELIEVERGENWORKER / RELIEVERFLO";
const ATTENDANCE_CROSS_TRAINING_LEGACY_FIELDS = [
  { field: "astat", label: "A.STAT", offset: 0 },
  { field: "areaofcrosstrain", label: "AREA OF CROSS TRAIN", offset: 1 },
  { field: "remarks", label: "REMARKS", offset: 2 },
];
const ATTENDANCE_RELIEVER_FIELDS = [
  { field: "shift", label: "SHIFT", offset: 0 },
  { field: "astat", label: "A.STAT", offset: 1 },
  { field: "areaofreliever", label: "AREA OF RELIEVER", offset: 2 },
  { field: "nameofreliever", label: "NAME OF RELIEVER", offset: 3 },
];
const ATTENDANCE_RELIEVER_LEGACY_FIELDS = [
  { field: "astat", label: "A.STAT", offset: 0 },
  { field: "areaofreliever", label: "AREA OF RELIEVER", offset: 1 },
  { field: "nameofreliever", label: "NAME OF RELIEVER", offset: 2 },
];
const TARDINESS_SUMMARY_COLUMNS = [
  { label: "MONTH", aliases: ["MONTH"] },
  { label: "WEEK", aliases: ["WEEK"] },
  { label: "DATE", aliases: ["DATE"] },
  { label: "EMPCODE", aliases: ["EMPCODE", "EMPLOYEE CODE", "EMP CODE"] },
  { label: "FULL NAME", aliases: ["FULLNAME", "FULL NAME", "EMPLOYEE NAME", "NAME"] },
  { label: "SECTION-BLDG", aliases: ["SECTION BLDG", "SECTION/BLDG", "SECTION-BLDG"] },
  { label: "POSITION", aliases: ["POSITION"] },
  {
    label: "OCCURRENCE",
    aliases: ["OCCURRENCE", "OCCURENCE", "OCURRENCE"],
  },
];
const IDR_TABLE_COLUMNS = [
  { label: "NO", aliases: ["NO", "NUMBER", "SERIAL NO"] },
  {
    label: "EMPLOC",
    aliases: [
      "EMPLOC",
      "EMP LOC",
      "EMPLOYEE LOCATION",
      "EMPCODE",
      "EMP CODE",
      "EMPLOYEE CODE",
    ],
  },
  {
    label: "FULL NAME",
    aliases: ["FULL NAME", "FULLNAME", "EMPLOYEE NAME", "NAME"],
  },
  {
    label: "AREA",
    aliases: [
      "AREA",
      "AREA ASSIGNMENT",
      "AREA ASSIGNMENT/SECTION",
      "SECTION",
      "SECTION-BLDG",
      "SECTION/BLDG",
    ],
  },
  { label: "POSITION", aliases: ["POSITION"] },
];
const IDR_ENTRY_FIELDS = [
  {
    field: "emploc",
    label: "Emploc",
    aliases: [
      "EMPLOC",
      "EMP LOC",
      "EMPLOYEE LOCATION",
      "EMPCODE",
      "EMP CODE",
      "EMPLOYEE CODE",
    ],
    required: true,
  },
  {
    field: "fullname",
    label: "Full Name",
    aliases: ["FULL NAME", "FULLNAME", "EMPLOYEE NAME", "NAME"],
    required: true,
  },
  {
    field: "area",
    label: "Area",
    aliases: [
      "AREA",
      "AREA ASSIGNMENT",
      "AREA ASSIGNMENT/SECTION",
      "SECTION",
      "SECTION-BLDG",
      "SECTION/BLDG",
    ],
    type: "dropdown",
  },
  { field: "position", label: "Position", aliases: ["POSITION"], type: "dropdown" },
  {
    field: "offensedate",
    label: "Offense/Incident Date",
    aliases: ["OFFENSE/INCIDENT DATE", "OFFENSE DATE", "INCIDENT DATE"],
    type: "date",
    required: true,
  },
  { field: "month", label: "Month", aliases: ["MONTH"], type: "month" },
  {
    field: "noofinfractioncommitted",
    label: "No. of Infraction Committed",
    aliases: [
      "NO. OF INFRACTION COMMITTED",
      "NO OF INFRACTION COMMITTED",
      "NO. OF INFRACTIONS COMMITTED",
      "NUMBER OF INFRACTIONS COMMITTED",
    ],
    type: "dropdown",
  },
  {
    field: "articleviolation",
    label: "Article Violation",
    aliases: ["ARTICLE VIOLATION"],
  },
  {
    field: "infractions",
    label: "Infractions",
    aliases: ["INFRACTIONS"],
    type: "dropdown",
  },
  {
    field: "casedetail",
    label: "Case Detail",
    aliases: ["CASE DETAIL"],
    type: "dropdown",
  },
  {
    field: "casesubdetail",
    label: "Case Sub Detail",
    aliases: ["CASE SUB DETAIL", "CASE SUB-DETAIL", "CASE SUBDETAIL"],
    type: "dropdown",
  },
  {
    field: "disciplinaryaction",
    label: "Disciplinary Action",
    aliases: ["DISCIPLINARY ACTION"],
    type: "dropdown",
  },
  {
    field: "datenoticeexplainissued",
    label: "Date Notice to Explain (NTE) Issued",
    aliases: [
      "DATE NOTICE TO EXPLAIN (NTE) ISSUED",
      "DATE NOTICE TO EXPLAIN NTE ISSUED",
      "DATE OF NOTICE TO EXPLAIN ISSUED",
      "DATE NTE ISSUED",
    ],
    type: "date",
  },
  {
    field: "dateofnoticedecision",
    label: "Date of Notice of Decision",
    aliases: ["DATE OF NOTICE OF DECISION", "DATE NOTICE OF DECISION"],
    type: "date",
  },
  {
    field: "sectionheadapproveddateofsuspension",
    label: "Section Head Approved Date of Suspension",
    aliases: [
      "SECTION HEAD APPROVED DATE OF SUSPENSION",
      "SECTION HEAD APPROVED SUSPENSION DATE",
    ],
    type: "date",
  },
  { field: "status", label: "Status", aliases: ["STATUS"], type: "dropdown" },
  { field: "remarks", label: "Remarks", aliases: ["REMARKS"], type: "dropdown" },
];
const IDR_SUMMARY_COLUMNS = [
  {
    key: "fullName",
    label: "Employee's Name",
    aliases: ["EMPLOYEE'S NAME", "FULL NAME", "EMPLOYEE NAME", "NAME"],
  },
  { key: "position", label: "Position", aliases: ["POSITION"] },
  {
    key: "offenseDate",
    label: "Offense/Incident Date",
    aliases: ["OFFENSE/INCIDENT DATE", "OFFENSE DATE", "INCIDENT DATE"],
  },
  { key: "aging", label: "Aging", derived: true },
  {
    key: "infractionCount",
    label: "No. of Infraction Committed",
    aliases: [
      "NO. OF INFRACTION COMMITTED",
      "NO OF INFRACTION COMMITTED",
      "NO. OF INFRACTIONS COMMITTED",
      "NUMBER OF INFRACTIONS COMMITTED",
    ],
  },
  { key: "infractions", label: "Infractions", aliases: ["INFRACTIONS"] },
  { key: "caseDetail", label: "Case Detail", aliases: ["CASE DETAIL"] },
  {
    key: "disciplinaryAction",
    label: "Disciplinary Action",
    aliases: ["DISCIPLINARY ACTION"],
  },
  {
    key: "sectionHeadApprovedDate",
    label: "Section Head Approved Date of Suspension",
    aliases: [
      "SECTION HEAD APPROVED DATE OF SUSPENSION",
      "SECTION HEAD APPROVED SUSPENSION DATE",
    ],
  },
  { key: "remarks", label: "Remarks", aliases: ["REMARKS"] },
];
const IDR_SUMMARY_STATUS_COLUMNS = [
  { key: "servedclosed", label: "Served/Closed" },
  { key: "ongoing", label: "On Going" },
  { key: "pending", label: "Pending" },
  { key: "resigned", label: "Resigned" },
];
const IDR_MONTH_NAMES = [
  "JANUARY",
  "FEBRUARY",
  "MARCH",
  "APRIL",
  "MAY",
  "JUNE",
  "JULY",
  "AUGUST",
  "SEPTEMBER",
  "OCTOBER",
  "NOVEMBER",
  "DECEMBER",
];
const IDR_DROPDOWN_OPTIONS = {
  area: [
    "WIP",
    "WIP - SEASONAL",
    "COMPLIANCE",
    "CROSS TRAINEE - PM",
    "RELIEVER - GEN WORKER",
    "COMPLIANCE - RELIEVER",
    "FLO - BUFFER",
    "COORDINATOR",
    "SALES",
    "FLO",
    "RAW MAT",
    "PRE-WEIGHING",
    "PM",
    "WASHING AREA",
    "FG",
    "FG-SANDOVAL",
    "TRANSPORT",
  ],
  position: [
    "CROSSTRAINEE- PM STOCKMAN",
    "DRIVER",
    "EMPLOYEES SELLING",
    "ENCODER",
    "ENCODER/RUNNER",
    "ENCODER/STOCKMAN",
    "FG QC",
    "FORKLIFT OPERATOR",
    "FORKLIFT OPERATOR RM",
    "GALLON STICKERING",
    "GEN WORKER",
    "GEN WORKER - RELIEVER",
    "GENERAL WORKER",
    "HAPA MACHINE OPERATOR",
    "HELPER",
    "HYBRID FORKLIFT OPS/LINE LEADER",
    "ISSUANCE",
    "LAY OUTING",
    "LAYOUTING",
    "LIQUID PREPARATION",
    "LOCAL SALES COORDINATOR",
    "MACHINE LABELING",
    "MACHINE OPERATOR",
    "MANUAL LABELING",
    "MARKETING HELPER",
    "MIP ENCODER/ ONLINE SELLING",
    "ONLINE SELLING",
    "PALLET & CONTAINER CLEANER",
    "PICKER",
    "PILER",
    "POS OPERATOR",
    "PRINTING",
    "Q.C TAPING",
    "QC",
    "QC SAUCES",
    "RE Q.C",
    "RE-QC",
    "RE-QC STOCKMAN",
    "RECEIVER",
    "RECEIVER ENCODER",
    "RECEIVER/ASSIGNED AT SANDOVAL",
    "RECEIVING/ ISSUANCE ASST",
    "RELIEVER/BUFFER - FORKLIFT OPTR",
    "RUNNER/ENCODER",
    "SALES COORDINATOR",
    "SHIFT RECIEVER TL/ ORACLE ENCODER",
    "SHIFT RECIEVER/ ORACLE ENCODER",
    "SHIFT TEAM LEADER",
    "SHIFT TEAM LEADER/ RECEIVER",
    "SHRINK WRAPPING",
    "SHRINK WRAPPING M.O",
    "STICKERING",
    "STICKERING MIXES",
    "STICKERING MIXES TEAM LEADER",
    "STICKERING SAUCES",
    "STICKERING TEAM LEADER",
    "STOCKMAN",
    "STOCKMAN/CHECKER",
    "TEAM LEADER",
    "TEAM LEADER LABEL SAUCES",
    "TEAM LEADER MARIWASA",
    "TEAM LEADER SHRINK WRAPPE",
    "TEAM LEADER STOCKMAN",
    "UTILITY",
    "UTILITY COLD STORAGED",
    "WASHER",
    "WIP SEASONAL",
  ],
  noofinfractioncommitted: [
    "1ST OFFENSE",
    "2ND OFFENSE",
    "3RD OFFENSE",
    "4TH OFFENSE",
    "5TH OFFENSE",
  ],
  infractions: [
    "ATTENDANCE AND PUNCTUALITY",
    "ON PUBLIC HEALTH, SAFETY AND SECURITY",
    "INSUBORDINATION, DISOBEDIENCE AND OTHER MISBEHAVIOR",
    "NOT FOLLOWING COMPANY'S RULES AND REGULATIONS",
    "UNIFORM STANDARDS AND PERSONAL PROTECTIVE EQUIPMENT (PPE)",
    "DISCOURTESY/DISRESPECT/CONDUCT UNBECOMING/MISBEHAVIOR",
    "ACTS/OMISSIONS AND PENALTIES",
    "ON PUBLIC MORALS",
    "ON PUBLIC HEALTH, SAFETY AND SECURITY SECTION I (ON COMPANY PROPERTIES)",
    "OFFENSES AGAINST COMPANY INTERESTS",
    "MISBEHAVIOR",
    "UNJUSTIFIED DEVIATION FROM EXISTING COMPANY OR DEPARTMENTAL",
    "TAKING UNAUTHORIZED BREAK",
  ],
  casedetail: [
    "NOT FOLLOWING SAFETY MEASURES AND GOOD MANUFACTURING PRACTICES (GMP) AND SANITATION STANDARD OPERATING PROCEDURES (SSOP):",
    "TARDINESS",
    "ABSENT WITHOUT OFFICIAL LEAVE (AWOL) / UNEXCUSED ABSENCE",
    "NEGLIGENCE IN THE USE OF COMPANY EQUIPMENT",
    "NEGLIGENCE IN THE PERFORMANCE OF DUTY",
    "NOT FOLLOWING SAFETY MEASURES AND GOOD MANUFACTURING PRACTICES (GMP) AND SANITATION STANDARD OPERATING PROCEDURES (SSOP)",
    "LOITERING",
    "WAS FOUND IN POSSESSION OF A PROHIBITED ITEM",
    "UNAUTHORIZED USED OF COMPANY EQUIPMENT",
    "NEGLIGENCE IN THE PERFORMANCE OF ONE'S ASSIGNED DUTY.",
    "CONCEALING OR FAILING TO REPORT A KNOWN VIOLATION OF COMPANY POLICY.",
    "LOCKER ROOM VIOLATION",
    "NEGLIGENCE ON SAFETY PRECAUTIONS",
    "NEGLECT OF DUTY",
    "ABSENT WITHOUT OFFICIAL LEAVE (AWOL)",
    "SLEEPING DURING WORK HOURS",
    "NOT WEARING PERSONAL PROTECTIVE EQUIPMENT (PPE)",
    "DISRESPECT OF APPOINTED AUTHORITY",
    "PROHIBITED LOOSE ITEMS AND GMP/SAFETY COMPLIANCE.",
    "OFFENSES AGAINST PERSONS",
    "ALCOHOLISM",
    "NEGLIGENCE OR NEGLECT IN THE PERFORMANCE OF ONE'S ASSIGNED DUTIES",
    "NEGLIGENCE IN THE PERFORMANCE OF ONE'S ASSIGNED DUTIES.",
    "FOOD ITEMS",
    "NEGLECT IN THE CARE AND HANDLING OF COMPANY PROPERTY AND ASSETS RESULTING IN ACTUAL LOSS OR DAMAGE",
    "FOOD ITEMS ARE PROHIBITED INSIDE WAREHOUSES",
    "EMPLOYEES ARE STRICTLY PROHIBITED FROM USING SOCIAL MEDIA AND PERSONAL ELECTRONIC COMMUNICATIONS (INCLUDING SMS MESSAGES AND CELLULAR PHONE CALLS) DURING WORK HOURS UNLESS EXPRESSLY ALLOWED IN WRITING BY THEIR DEPARTMENT HEAD. PERFORMING ACTIVITIES WHICH ARE PERSONAL IN NATURE, DURING COMPANY TIME.",
    "NEGLIGENCE OR NEGLECT IN THE PERFORMANCE OF ONE'S ASSIGNED DUTIES.",
    "AWOL",
    "PROHIBITS UNAPPROVED FOOD, DRINKS, OR BEVERAGE CONTAINERS WITHIN NON-DESIGNATED",
    "IMPROPER PREPARATION OF PACKAGING MATERIALS",
    "AWOL ",
    "OVER BREAK TIME",
  ],
  casesubdetail: [
    "EMPLOYEE REPORTED AN INABILITY TO SECURE A COMMUTE TO THE WORKPLACE; ABSENCE IS MARKED AS UNEXCUSED PER COMPANY ATTENDANCE POLICY.",
    "EMPLOYEE WAS ABSENT WITHOUT PRIOR AUTHORIZATION TO ATTEND TO PERSONAL ADMINISTRATIVE MATTERS (PROCESSING OF CIVIL DOCUMENTS).",
    "EMPLOYEE WAS ABSENT WITHOUT PRIOR AUTHORIZATION TO ATTEND TO PERSONAL MATTERS.",
    "CAUGHT SITTING ON THE BOXES OF PRODUCTS.",
    "REPORTED LATE FOR WORK. THE EMPLOYEE WAS DENIED ENTRY AND THE SHIFT WAS MARKED AS AN UNAUTHORIZED ABSENCE.",
    "THE ABSENCE WAS TAKEN WITHOUT A SUBMITTED WRITTEN REQUEST OR OFFICIAL MANAGEMENT APPROVAL.",
    "NO INFORMATION REGARDING THE ABSENCE HAS BEEN RECEIVED.",
    "PARKED EQUIPMENT (PALLET MOVER) IN AN UNAUTHORIZED AREA, VIOLATING SAFETY PROTOCOLS REGARDING EQUIPMENT STORAGE.",
    "DURING THE PERFORMANCE OF ASSIGNED DUTIES, THE EMPLOYEE FAILED TO EXERCISE DUE CARE, RESULTING IN A SPILL OF RAW MATERIALS.",
    "NON-COMPLIANCE WITH ESTABLISHED SANITATION PROTOCOLS.",
    "CAUGHT SITTING ON THE WORKING AREA DURING WORKING HOURS",
    "REPORTED LATE FOR WORK.",
    "ABSENCE WAS DUE TO LATE WAKING, RESULTING IN FAILURE TO REPORT TO WORK.",
    "FOUND PROHIBITED ITEM (LOZENGES) INSIDE HER BAG",
    "THE EMPLOYEE FAILED TO REPORT FOR WORK DUE TO LACK OF SUFFICIENT PERSONAL BUDGET.",
    "ABSENCE WAS DUE TO WENT HOME TO THE PROVINCE WITHOUT PRIOR APPROVAL",
    "ABSENT DUE TO STOMACH PAIN - NO PRIOR NOTICE TO COORDINATOR",
    "INITIALLY, HE INFORMED MANAGEMENT THAT HE WOULD BE ARRIVING LATE DUE TO ATTENDING HIS CHILD'S SCHOOL AWARDING CEREMONY. HOWEVER, HE LATER COMMUNICATED THAT HE WOULD NO LONGER BE REPORTING FOR WORK THAT DAY.",
    "OPERATING A FORKLIFT UNIT WITHOUT AUTHORIZATION. CONSIDERING THAT YOU ARE NOT DESIGNATED NOR TRAINED AS A FORKLIFT OPERATOR.",
    "IDENTIFIED THAT THERE WAS A LOADING DISCREPANCY WAS FOUND TO BE SHORT BY 27 CASES. THE ORDERED QUANTITY WAS 149 CASES, HOWEVER ONLY 122 CASES WERE LOADED INTO THE CONTAINER.",
    "NOTED ON NON-DISCLOSURE OF UNAUTHORIZED FORKLIFT USAGE, DESPITE THE PERSONNEL HAVING PRIOR KNOWLEDGE OF THE SITUATION.",
    "DURING A RANDOM LOCKER AUDIT CONDUCTED ON FEBRUARY 14, 2026, IT WAS REPORTED THAT CANDY WRAPPERS WAS DISCOVERED INSIDE YOUR BAG STORED WITHIN YOUR ASSIGNED LOCKER.",
    "RECKLESS OPERATION OF FORKLIFT, LEADING TO A NEAR-COLLISION WITH A EMPLOYEE WITHIN THE AREA.",
    "UNABLE TO REPORT FOR DUTY DUE TO UNANTICIPATED VEHICLE MAINTENANCE ISSUES",
    "WRONG PRINTING OF MASTER CARTON.",
    "NOT FOLLOWED THE FIRST IN FIRST OUT (FIFO) PROCEDURE DURING ISSUANCE.",
    "ABSENT DUE TO DENTAL DISTRESS AND PHYSICAL MALAISE (HANGOVER).",
    "UNAUTHORIZED BREAK RESULTS IN A FAILURE TO PERFORM ASSIGNED TASKS",
    "WHILE PERFORMING LIFTING OPERATIONS, THE FORKLIFT OPERATOR INADVERTENTLY MADE CONTACT WITH THE RACKING SUPPORT, RESULTING IN A LOCALIZED COLLISION.",
    "PRESUMED THAT THERE WAS NO DUTY IN THE LIQUID PREPARATION AREA.",
    "NO INFORMATION REGARDING THE ABSENCE.",
    "UNABLE TO REPORT FOR DUTY DUE TO TRANSPORTATION DIFFICULTIES ENCOUNTERED DURING TRAVEL FROM QUEZON PROVINCE TO MANILA.",
    "NEGLIGENCE IN PERFORMING YOUR ASSIGNED DUTIES IS DEEMED UNJUSTIFIED, EVEN IF IT WAS UNINTENTIONAL. IT REMAINS YOUR RESPONSIBILITY TO ENSURE THAT YOUR TASKS ARE CARRIED OUT CORRECTLY AND THAT THE SAFETY OF THE PEOPLE AROUND YOU AND THE PRODUCT IS MAINTAINED.",
    "ACCIDENTALLY FELL TO THE GROUND 1 CASES OF BARBECUE MARINADE (11.83OZ)",
    "UNABLE TO RETURN FROM THE PROVINCE.",
    "BROUGHT HIS FATHER TO THE HOSPITAL (NO FURTHER INFORMATION PROVIDED).",
    "DURING ROUNDS OF GS COORDINATOR, YOU WERE FOUND SLEEPING AT B5 IN THE FG AREA.",
    "FAILED TO WEAR HAIRNET AND SAFETY VEST.",
    "ABSENT WITHOUT PRIOR NOTICE AND AUTHORIZATION.",
    "DISRESPECTFUL CONDUCT TOWARD HIS COORDINATOR DURING AN INQUIRY IN HIS UNAUTHORIZED SLEEPING DURING SHIFT HOURS AND NON-COMPLIANCE ON WEARING REQUIRED PPE.",
    "NON-COMPLIANCE WITH PPE PROTOCOL (NOT WEARING SAFETY VEST)",
    "REPORTED LATE FOR WORK.",
    "POSSESSION OF PROHIBITED LOOSE ITEM INSIDE WAREHOUSE (COINS).",
    "THE ENROLLMENT OF HIS CHILD HAS NOT YET BEEN COMPLETED; HOWEVER, THERE IS NO OFFICIALLY APPROVED LEAVE FROM THE COORDINATOR.",
    "THE EMPLOYEE FILED A LEAVE REQUEST TO CELEBRATE HIS SPOUSE'S BIRTHDAY; HOWEVER, THE REQUEST WAS NOT APPROVED DUE TO OPERATIONAL MANPOWER REQUIREMENTS. DESPITE THE DISAPPROVAL OF THE LEAVE APPLICATION, THE EMPLOYEE STILL FAILED TO REPORT FOR WORK AS SCHEDULED.",
    "ABSENT WITHOUT OFFICIAL LEAVE OR PRIOR APPROVAL FROM THE COORDINATOR TO OBTAIN A DRIVER'S LICENSE AND PURCHASE A MOTORCYCLE.",
    "UNEXCUSED ABSENCE DUE TO UNAUTHORIZED OUT-OF-TOWN TRAVEL, CHARACTERIZED BY A FAILURE TO FILE AN OFFICIAL LEAVE OF ABSENCE AND LACK OF COORDINATOR APPROVAL.",
    "DISCOURTESY, DISRESPECT AGAINST AN OFFICER.",
    "REPORTING FOR WORK UNDER THE INFLUENCE OF ALCOHOL.",
    "THE EMPLOYEE GAVE PRIOR NOTICE REGARDING THEIR ABSENCE; HOWEVER, NO OFFICIAL LEAVE FORM WAS FILED.",
    "FOUND ASLEEP WHILE ON DUTY IN THE MOTOR POOL AREA",
    "ABSENT WITHOUT OFFICIAL LEAVE OR PRIOR APPROVAL FROM THE COORDINATOR DUE TO PERSONAL PROBLEM.",
    "FAILURE TO EXERCISE REASONABLE CARE/DILIGENCE DURING THE RECEIVING PROCESS, RESULTING IN UNINTENDED INVENTORY ERRORS ACROSS LEGACY AND ORACLE SYSTEMS.",
    "FAILED TO SECURE BACK-TO-WORK CLEARANCE AND WAS DENIED ENTRY TO THE PLANT DUE TO A MISSING COMPANY ID.",
    "COLLIDED WITH WAREHOUSE RACKING, RESULTING IN DEFORMATION",
    "STORING FLAVORED DRINKS (COFFEE) OUTSIDE OF DESIGNATED AREAS.",
    "POSSESSION OF PROHIBITED LOOSE ITEM INSIDE WAREHOUSE (COINS AND PAPER BILLS).",
    "INVOLVEMENT IN THE EQUIPMENT DAMAGE INVOLVING THE B3 PALLET MOVER AS ONE OF ITS DESIGNATED USERS",
    "UNAUTHORIZED ITEMS WERE DISCOVERED AT THEIR DESIGNATED WORKSTATION DURING AN INSPECTION.",
    "UNABLE TO REPORT FOR WORK TODAY DUE TO THE UNAVAILABILITY OF WATER AT THEIR PLACE OF RESIDENCE.",
    "HE TOOK A SICK LEAVE, BUT HAS NOT SUBMITTED THE REQUIRED FIT-TO-WORK CERTIFICATE TO SUPPORT THE ABSENCE",
    "SEEN USING A PERSONAL PHONE INSIDE THE SANDOVAL OFFICE DURING WORK HOURS.",
    "PRODUCTS DECLARED AS LEAKING HAVE BEEN SENT FOR STICKERING",
    "NO INFO",
    "A PLASTIC MINERAL BOTTLE WAS DISCOVERED INSIDE A CRATE WITHIN THE WAREHOUSE PREMISES.",
    "WOKE UP LATE",
    "UNABLE TO REPORT FOR DUTY DUE TO A FAILURE TO PRESENT THEIR COMPANY IDENTIFICATION CARD UPON ENTRY.",
    "SLEEPING WHILE ON DUTY",
    "IMPROPER PREPARATION OF PACKAGING MATERIALS",
    "ABSENT WITHOUT OFFICIAL LEAVE",
    "OVER BREAK ON EARLY MORNING BREAK",
  ],
  disciplinaryaction: [
    "2 DAYS SUSPENSION",
    "1 DAY SUSPENSION",
    "WRITTEN WARNING",
    "3 DAYS SUSPENSION",
    "4 DAYS SUSPENSION",
    "3 DAYS SUSPENSON",
    "6 DAYS SUSPENSION",
    "2 DAY SUSPENSION",
    "DISMISSAL",
  ],
  status: ["OPEN", "CLOSED"],
  remarks: ["SERVED/CLOSED", "ON GOING", "PENDING", "RESIGNED"],
};
const TARDINESS_EDITABLE_FIELDS = [
  { field: "week", label: "WEEK", aliases: ["WEEK"] },
  { field: "timein", label: "TIME IN", aliases: ["TIME IN"] },
  { field: "lateperminute", label: "LATE PER MINUTE", aliases: ["LATE PER MINUTE"] },
  { field: "label", label: "LABEL", aliases: ["LABEL"] },
  {
    field: "statusidr",
    label: "STATUS / IDR",
    aliases: ["STATUS / IDR", "STATUS IDR"],
    options: [
      { value: "", label: "(EMPTY)" },
      { value: "TRANSFER", label: "TRANSFER" }
    ]
  },
  {
    field: "transfertoidr",
    label: "TRANSFER TO IDR",
    aliases: ["TRANSFER TO IDR"],
    options: [
      { value: "", label: "SELECT YES OR NO", disabled: true },
      { value: "YES", label: "YES" },
      { value: "NO", label: "NO" }
    ]
  }
];
const TARDINESS_LATE_RANGES = {
  "0": "1-10",
  "1": "11-20",
  "2": "21-30",
  "3": "31-40",
  "4": "41-50",
  "5": "51-60",
  "6": "60 ONWARDS"
};
const TARDINESS_SUMMARY_RANGES = ["0", "1", "2", "3", "4", "5", "6"]
  .map((label) => TARDINESS_LATE_RANGES[label]);
const ATTENDANCE_CELL_CATEGORIES = [
  "√",
  "AB",
  "LV",
  "SPD",
  "NON OPS",
  "UA",
  "SL",
  "EL",
  "NS",
  "RD",
  "RDOD",
];
const ATTENDANCE_SUMMARY_ROWS = [
  { label: "AM" },
  { label: "PM" },
  { label: "TOTAL PRESENT", status: "√" },
  { label: "DAILY TOTAL ABSENT", status: "AB" },
  { label: "DAILY TOTAL UNAUTHORIZED ABSENT", status: "UA" },
  { label: "DAILY TOTAL LEAVE", status: "LV" },
  { label: "DAILY TOTAL SICK LEAVE", status: "SL" },
  { label: "DAILY TOTAL EMERGENCY LEAVE", status: "EL" },
  { label: "DAILY TOTAL SUSPENDED", status: "SPD" },
  { label: "DAILY TOTAL NO SCHEDULE", status: "NS" },
  { label: "DAILY TOTAL NON OPS", status: "NON OPS" },
  { label: "DAILY TOTAL RD", status: "RD" },
  { label: "DAILY TOTAL RDOD", status: "RDOD" },
];
const ATTENDANCE_SHIFT_OPTIONS = ["AM", "PM"];
const REPORT_STATUS_LEGEND = [
  { label: "PRESENT", code: "√" },
  { label: "UNAUTHORIZED ABSENT", code: "UA" },
  { label: "ABSENT", code: "AB" },
  { label: "SICK LEAVE", code: "SL" },
  { label: "LEAVE", code: "LV" },
  { label: "EMERGENCY LEAVE", code: "EL" },
  { label: "SUSPENDED", code: "SPD" },
  { label: "NO SCHEDULE", code: "NS" },
  { label: "NON OPS", code: "NON OPS" },
  { label: "REST DAY", code: "RD" },
  { label: "RDOD", code: "RDOD" }
];
const SIL_SUMMARY_COLUMNS = [
  { label: "NO", aliases: ["NO", "NUMBER", "SERIAL NO"] },
  { label: "EMPCODE", aliases: ["EMPCODE", "EMPLOYEE CODE", "EMP CODE"] },
  { label: "FULL NAME", aliases: ["FULL NAME", "EMPLOYEE NAME", "NAME"] },
  { label: "AREA", aliases: ["AREA", "AREA ASSIGNMENT/SECTION", "AREA ASSIGNMENT", "SECTION"] },
  { label: "POSITION", aliases: ["POSITION"] },
  { label: "DATE HIRED", aliases: ["DATE HIRED", "DATE OF HIRE", "HIRING DATE"] },
  { label: "RATE", aliases: ["RATE"] }
];
const BUILT_IN_DASHBOARD_TITLES = {
  manning: "PLANTILLA",
  sil: "SIL",
  masterlist: "MASTERLIST",
  attendance: "ATTENDANCE",
  others: "REPORTS",
  "dashboard 1": "M.O.M",
  "mfr dashboard": "MFR",
  mfr: "DAILY MANNING",
  "dashboard 2": "TARDINESS MONITORING",
  "dashboard 3": "ABSENT MONITORING",
  "leave monitoring": "LEAVE MONITORING",
  "dashboard 5": "Employee Disciplinary and Attendance Incident Reports"
};

const state = {
  checkingAppAssets: false,
  lastAppAssetCheckAt: 0,
  user: null,
  profile: null,
  sources: [],
  activeCategory: "",
  activeDashboard: "manning",
  spreadsheetMetadataCache: new Map(),
  leaveApprovalNotifications: [],
  leaveApprovalNotificationsLoaded: false,
  leaveApprovalNotificationsLoading: false,
  leaveApprovalPendingCount: 0,
  leaveApprovalNotificationTimer: 0,
  selectedLeaveRows: new Map(),
  changingPassword: false,
  manningSectionSummaryOpen: false,
  manningSummaryEdits: {},
  manningSummarySaveQueue: Promise.resolve(),
  manningSummarySaveVersion: 0,
  manningSummarySaveCount: 0,
  manningSummaryLoadToken: 0,
  manningRequirementsBySection: new Map(),
  manningRequirementsLoaded: false,
  manningRequirementsError: "",
  manningSpecialCountsBySection: new Map(),
  manningSpecialCountsLoaded: false,
  manningSpecialCountsError: "",
  absentAttendanceDates: [],
  absentAttendanceLoadErrors: [],
  absentAttendanceSyncError: "",
  absentAttendanceSheetCount: 0,
  absentAttendanceLoading: false,
  absentDetailsByKey: new Map(),
  absentDetailsLoaded: false,
  absentDropdownOptionsLoaded: false,
  absentSpreadsheetDetailsLoaded: false,
  absentDetailsLoadError: "",
  absentDetailsRowIndex: null,
  absentEditRowIndex: null,
  savingAbsentDetails: false,
  mfrAttendanceSheets: [],
  mfrTardinessByDate: new Map(),
  mfrTardinessSourceCount: 0,
  mfrRequiredTotal: 0,
  mfrRequiredLoaded: false,
  mfrAvailableDates: [],
  mfrLoadToken: 0,
  mfrLoading: false,
  mfrWeeklyLoadToken: 0,
  mfrReportSlide: 0,
  spreadsheetId: "",
  sheetName: "",
  headerRowNumber: 0,
  sheets: [],
  headers: [],
  rows: [],
  rowIndexByReference: new Map(),
  rawRows: [],
  displayRows: [],
  manningReferenceEmployees: new Map(),
  manningReferenceIncompleteCodes: [],
  manningReferenceAreaOptions: [],
  manningReferencePositionOptions: [],
  masterlistStatusCounts: null,
  dashboardDropdownOptions: {},
  dashboardHiddenDropdownOptions: {},
  dropdownOptionContext: null,
  savingDropdownOption: false,
  rowNumbers: [],
  memberReportSeparatedTable: null,
  memberReportNotice: "",
  masterlistSummaryOpen: false,
  masterlistAttritionOpen: false,
  reportsClientRequiredByArea: new Map(),
  reportsClientRequiredNotice: "",
  momWeekFilterManuallySelected: false,
  monitoringWeekFilterManuallySelected: false,
  momCurrentMeetingStartRowNumber: null,
  momDraftRows: [],
  savingMomRows: false,
  savingMomCells: 0,
  editingEmpCode: null,
  editingRowSnapshot: null,
  editingRowNumber: null,
  masterlistEditMode: null,
  leaveEmployeeLookupRequest: 0,
  openingRow: false,
  savingRow: false,
  attendanceCellSaveCount: 0,
  readingMikaUpload: false,
  savingMikaUpload: false,
  mikaUploadRows: null,
  qualifyRecords: [],
  qualifyManualRecords: [],
  mikaUploadReadToken: 0,
  deletingRow: false,
  isRefreshing: false,
  isAttendanceSummaryLoading: false,
  attendanceSummaryRangeInitialized: false,
  tardinessEditRowIndex: null,
  tardinessEditRowSnapshot: null,
  tardinessEditEmpCode: null,
  savingTardinessRow: false,
  idrDetailsRowIndex: null,
  idrEditRowIndex: null,
  idrEditRowSnapshot: null,
  idrEditEmpLoc: null,
  savingIdrRow: false,
  savingTardinessEntry: false,
  tardinessEmployeeLookupTimer: null,
  tardinessEmployeeLookupRequest: 0,
  readingTardinessUpload: false,
  validatingTardinessUpload: false,
  savingTardinessUpload: false,
  tardinessUploadRows: null,
  tardinessUploadDuplicates: [],
  tardinessUploadReadToken: 0,
  savingTardinessBackup: false,
  loadingTardinessArchives: false,
  tardinessArchiveReadToken: 0,
  tardinessArchives: [],
  tardinessArchiveMode: false,
  tardinessArchiveName: "",
  rowEmployeeLookupTimer: null,
  rowEmployeeLookupRequest: 0,
  tardinessSummaryRows: [],
  searchRenderTimer: null,
  dataLoadId: 0,
  appUpdatePending: false,
  tableProgress: 0,
  tableProgressTimer: null,
  tableProgressHideTimer: null
};

function getStateRowIndex(row) {
  return state.rowIndexByReference.get(row) ?? -1;
}

function cancelScheduledSearchRender() {
  if (state.searchRenderTimer !== null) {
    window.clearTimeout(state.searchRenderTimer);
    state.searchRenderTimer = null;
  }
}

try {
  [
    "apps-google-sheets-api-key",
    "apps-google-spreadsheet-sources",
    "apps-google-active-spreadsheet-category",
    "apps-google-client-id",
    "apps-google-spreadsheet-id",
    "apps-google-spreadsheet-url",
    "apps-google-sheet-name"
  ].forEach((key) => localStorage.removeItem(key));
} catch (error) {
  console.warn("Could not clear obsolete public spreadsheet settings:", error);
}

const els = {
  manningDashboardView: document.querySelector("#manningDashboardView"),
  mfrDashboardView: document.querySelector("#mfrDashboardView"),
  mfrWeeklyDashboardView: document.querySelector("#mfrWeeklyDashboardView"),
  mfrReportCarouselTrack: document.querySelector("#mfrReportCarouselTrack"),
  mfrReportPreviousButton: document.querySelector("#mfrReportPreviousButton"),
  mfrReportNextButton: document.querySelector("#mfrReportNextButton"),
  mfrReportSlideIndicator: document.querySelector("#mfrReportSlideIndicator"),
  mfrWeeklyReportPanel: document.querySelector("#mfrWeeklyReportPanel"),
  mfrMonthlyReportPanel: document.querySelector("#mfrMonthlyReportPanel"),
  mfrWeeklyMonthFilter: document.querySelector("#mfrWeeklyMonthFilter"),
  mfrWeeklyWeekFilter: document.querySelector("#mfrWeeklyWeekFilter"),
  mfrWeeklyRefreshButton: document.querySelector("#mfrWeeklyRefreshButton"),
  mfrWeeklyNotice: document.querySelector("#mfrWeeklyNotice"),
  mfrWeeklyLoadingProgress: document.querySelector("#mfrWeeklyLoadingProgress"),
  mfrWeeklyLoadingProgressBar: document.querySelector("#mfrWeeklyLoadingProgressBar"),
  mfrWeeklyLoadingProgressPercent: document.querySelector("#mfrWeeklyLoadingProgressPercent"),
  mfrWeeklyTitle: document.querySelector("#mfrWeeklyTitle"),
  mfrWeeklyHead: document.querySelector("#mfrWeeklyHead"),
  mfrWeeklyBody: document.querySelector("#mfrWeeklyBody"),
  mfrMonthlyTitle: document.querySelector("#mfrMonthlyTitle"),
  mfrMonthlyHead: document.querySelector("#mfrMonthlyHead"),
  mfrMonthlyBody: document.querySelector("#mfrMonthlyBody"),
  mfrFromDateFilter: document.querySelector("#mfrFromDateFilter"),
  mfrToDateFilter: document.querySelector("#mfrToDateFilter"),
  mfrRefreshButton: document.querySelector("#mfrRefreshButton"),
  mfrNotice: document.querySelector("#mfrNotice"),
  mfrLoadingProgress: document.querySelector("#mfrLoadingProgress"),
  mfrLoadingProgressBar: document.querySelector("#mfrLoadingProgressBar"),
  mfrLoadingProgressPercent: document.querySelector("#mfrLoadingProgressPercent"),
  mfrLoadErrorsPanel: document.querySelector("#mfrLoadErrorsPanel"),
  mfrLoadErrorsSummary: document.querySelector("#mfrLoadErrorsSummary"),
  mfrLoadErrorsList: document.querySelector("#mfrLoadErrorsList"),
  mfrWeeklyHeadcount: document.querySelector("#mfrWeeklyHeadcount"),
  mfrOverallRequirement: document.querySelector("#mfrOverallRequirement"),
  mfrOverallActual: document.querySelector("#mfrOverallActual"),
  mfrOverallAverage: document.querySelector("#mfrOverallAverage"),
  mfrDailyTitle: document.querySelector("#mfrDailyTitle"),
  mfrDailyHead: document.querySelector("#mfrDailyHead"),
  mfrDailyBody: document.querySelector("#mfrDailyBody"),
  mfrShiftSummaryTitle: document.querySelector("#mfrShiftSummaryTitle"),
  mfrShiftSummaryHead: document.querySelector("#mfrShiftSummaryHead"),
  mfrShiftSummaryBody: document.querySelector("#mfrShiftSummaryBody"),
  mfrSummaryChart: document.querySelector("#mfrSummaryChart"),
  mfrSummaryChartLegend: document.querySelector("#mfrSummaryChartLegend"),
  comingSoonView: document.querySelector("#comingSoonView"),
  comingSoonTitle: document.querySelector("#comingSoonTitle"),
  leaveApprovalNotificationsButton: document.querySelector("#leaveApprovalNotificationsButton"),
  leaveApprovalNotificationsCount: document.querySelector("#leaveApprovalNotificationsCount"),
  leaveApprovalNotificationsDialog: document.querySelector("#leaveApprovalNotificationsDialog"),
  closeLeaveApprovalNotificationsButton: document.querySelector("#closeLeaveApprovalNotificationsButton"),
  leaveApprovalNotificationsNotice: document.querySelector("#leaveApprovalNotificationsNotice"),
  leaveApprovalNotificationsList: document.querySelector("#leaveApprovalNotificationsList"),
  openLeaveApprovalDashboardButton: document.querySelector("#openLeaveApprovalDashboardButton"),
  sourceSelect: document.querySelector("#sourceSelect"),
  dashboardNav: document.querySelector(".nav"),
  userGreeting: document.querySelector("#userGreeting"),
  dashboardTitle: document.querySelector(".topbar h1"),
  sheetSelect: document.querySelector("#sheetSelect"),
  attendanceFromDateLabel: document.querySelector("#attendanceFromDateLabel"),
  attendanceFromDate: document.querySelector("#attendanceFromDate"),
  attendanceToDateLabel: document.querySelector("#attendanceToDateLabel"),
  attendanceToDate: document.querySelector("#attendanceToDate"),
  monitoringWeekFilterLabel: document.querySelector("#monitoringWeekFilterLabel"),
  monitoringWeekFilter: document.querySelector("#monitoringWeekFilter"),
  monitoringDateFilterLabel: document.querySelector("#monitoringDateFilterLabel"),
  monitoringDateFilter: document.querySelector("#monitoringDateFilter"),
  absentAttendanceFromDateLabel: document.querySelector("#absentAttendanceFromDateLabel"),
  absentAttendanceFromDate: document.querySelector("#absentAttendanceFromDate"),
  absentAttendanceToDateLabel: document.querySelector("#absentAttendanceToDateLabel"),
  absentAttendanceToDate: document.querySelector("#absentAttendanceToDate"),
  absentAttendanceNotice: document.querySelector("#absentAttendanceNotice"),
  momWeekFilterLabel: document.querySelector("#momWeekFilterLabel"),
  momWeekFilter: document.querySelector("#momWeekFilter"),
  reportsFromDateLabel: document.querySelector("#reportsFromDateLabel"),
  reportsFromDate: document.querySelector("#reportsFromDate"),
  reportsToDateLabel: document.querySelector("#reportsToDateLabel"),
  reportsToDate: document.querySelector("#reportsToDate"),
  sectionFilterLabel: document.querySelector("#sectionFilterLabel"),
  sectionFilterSelect: document.querySelector("#sectionFilterSelect"),
  manningSectionSummaryTopButton: document.querySelector("#manningSectionSummaryTopButton"),
  memberReportView: document.querySelector("#memberReportView"),
  memberReportNotice: document.querySelector("#memberReportNotice"),
  masterlistSummaryToolbar: document.querySelector("#masterlistSummaryToolbar"),
  masterlistSummaryButton: document.querySelector("#masterlistSummaryButton"),
  leaveSummaryButton: document.querySelector("#leaveSummaryButton"),
  leaveSummaryDialog: document.querySelector("#leaveSummaryDialog"),
  closeLeaveSummaryButton: document.querySelector("#closeLeaveSummaryButton"),
  leaveSummaryNotice: document.querySelector("#leaveSummaryNotice"),
  leaveTypeSummaryHead: document.querySelector("#leaveTypeSummaryHead"),
  leaveTypeSummaryBody: document.querySelector("#leaveTypeSummaryBody"),
  leaveStatusSummaryHead: document.querySelector("#leaveStatusSummaryHead"),
  leaveStatusSummaryBody: document.querySelector("#leaveStatusSummaryBody"),
  leaveSummaryChart: document.querySelector("#leaveSummaryChart"),
  leaveSummaryChartLegend: document.querySelector("#leaveSummaryChartLegend"),
  manningSectionSummaryPage: document.querySelector("#manningSectionSummaryPage"),
  manningSectionSummaryChartButton: document.querySelector("#manningSectionSummaryChartButton"),
  closeManningSectionSummaryButton: document.querySelector("#closeManningSectionSummaryButton"),
  manningSectionSummaryNotice: document.querySelector("#manningSectionSummaryNotice"),
  manningSectionSummaryHead: document.querySelector("#manningSectionSummaryHead"),
  manningSectionSummaryBody: document.querySelector("#manningSectionSummaryBody"),
  manningSectionSummarySpecialHead: document.querySelector("#manningSectionSummarySpecialHead"),
  manningSectionSummarySpecialBody: document.querySelector("#manningSectionSummarySpecialBody"),
  manningSectionSummaryTableView: document.querySelector("#manningSectionSummaryTableView"),
  manningSectionSummaryChartView: document.querySelector("#manningSectionSummaryChartView"),
  manningSummaryTotalRequired: document.querySelector("#manningSummaryTotalRequired"),
  manningSummaryTotalActive: document.querySelector("#manningSummaryTotalActive"),
  manningSummarySpecialTotalRequired: document.querySelector("#manningSummarySpecialTotalRequired"),
  manningSummarySpecialTotalActive: document.querySelector("#manningSummarySpecialTotalActive"),
  manningSummaryBarChart: document.querySelector("#manningSummaryBarChart"),
  manningSummarySpecialBarChart: document.querySelector("#manningSummarySpecialBarChart"),
  manningSummaryPieChart: document.querySelector("#manningSummaryPieChart"),
  manningSummaryPieLegend: document.querySelector("#manningSummaryPieLegend"),
  manningSummarySpecialPieChart: document.querySelector("#manningSummarySpecialPieChart"),
  manningSummarySpecialPieLegend: document.querySelector("#manningSummarySpecialPieLegend"),
  manningSummaryHeatmap: document.querySelector("#manningSummaryHeatmap"),
  manningSummarySpecialHeatmap: document.querySelector("#manningSummarySpecialHeatmap"),
  changePasswordButton: document.querySelector("#changePasswordButton"),
  changePasswordDialog: document.querySelector("#changePasswordDialog"),
  changePasswordForm: document.querySelector("#changePasswordForm"),
  currentPasswordInput: document.querySelector("#currentPasswordInput"),
  newAccountPasswordInput: document.querySelector("#newAccountPasswordInput"),
  confirmAccountPasswordInput: document.querySelector("#confirmAccountPasswordInput"),
  changePasswordMessage: document.querySelector("#changePasswordMessage"),
  closeChangePasswordButton: document.querySelector("#closeChangePasswordButton"),
  cancelChangePasswordButton: document.querySelector("#cancelChangePasswordButton"),
  submitChangePasswordButton: document.querySelector("#submitChangePasswordButton"),
  idrSummaryButton: document.querySelector("#idrSummaryButton"),
  idrQualifyButton: document.querySelector("#idrQualifyButton"),
  idrQualifyManualButton: document.querySelector("#idrQualifyManualButton"),
  idrSummaryDialog: document.querySelector("#idrSummaryDialog"),
  qualifyDialog: document.querySelector("#qualifyDialog"),
  closeQualifyButton: document.querySelector("#closeQualifyButton"),
  qualifyTableBody: document.querySelector("#qualifyTableBody"),
  qualifySearchInput: document.querySelector("#qualifySearchInput"),
  qualifyManualDialog: document.querySelector("#qualifyManualDialog"),
  closeQualifyManualButton: document.querySelector("#closeQualifyManualButton"),
  qualifyManualSearchInput: document.querySelector("#qualifyManualSearchInput"),
  qualifyManualTableBody: document.querySelector("#qualifyManualTableBody"),
  qualifyManualNewButton: document.querySelector("#qualifyManualNewButton"),
  qualifyManualRefreshButton: document.querySelector("#qualifyManualRefreshButton"),
  qualifyManualSummaryButton: document.querySelector("#qualifyManualSummaryButton"),
  qualifyManualEntryDialog: document.querySelector("#qualifyManualEntryDialog"),
  qualifyManualEntryForm: document.querySelector("#qualifyManualEntryForm"),
  closeQualifyManualEntryButton: document.querySelector("#closeQualifyManualEntryButton"),
  cancelQualifyManualEntryButton: document.querySelector("#cancelQualifyManualEntryButton"),
  saveQualifyManualEntryButton: document.querySelector("#saveQualifyManualEntryButton"),
  qualifyManualEntryMessage: document.querySelector("#qualifyManualEntryMessage"),
  qualifyManualEmpCode: document.querySelector("#qualifyManualEmpCode"),
  qualifyManualFullName: document.querySelector("#qualifyManualFullName"),
  qualifyManualMikaStatus: document.querySelector("#qualifyManualMikaStatus"),
  qualifyManualViolation: document.querySelector("#qualifyManualViolation"),
  qualifyManualIncidentDate: document.querySelector("#qualifyManualIncidentDate"),
  qualifyManualOffenseNumber: document.querySelector("#qualifyManualOffenseNumber"),
  qualifyManualLeftDays: document.querySelector("#qualifyManualLeftDays"),
  qualifyManualAvailmentDate: document.querySelector("#qualifyManualAvailmentDate"),
  qualifyManualEligibility: document.querySelector("#qualifyManualEligibility"),
  qualifySummaryButton: document.querySelector("#qualifySummaryButton"),
  qualifySummaryDialog: document.querySelector("#qualifySummaryDialog"),
  closeQualifySummaryButton: document.querySelector("#closeQualifySummaryButton"),
  qualifySummaryTotal: document.querySelector("#qualifySummaryTotal"),
  qualifySummaryEligible: document.querySelector("#qualifySummaryEligible"),
  qualifySummaryNotEligible: document.querySelector("#qualifySummaryNotEligible"),
  qualifySummaryExpired: document.querySelector("#qualifySummaryExpired"),
  qualifySummaryActiveStatus: document.querySelector("#qualifySummaryActiveStatus"),
  qualifySummaryViolationBody: document.querySelector("#qualifySummaryViolationBody"),
  qualifySummaryOffenseBody: document.querySelector("#qualifySummaryOffenseBody"),
  qualifySummaryChart: document.querySelector("#qualifySummaryChart"),
  qualifySummaryChartLegend: document.querySelector("#qualifySummaryChartLegend"),
  closeIdrSummaryButton: document.querySelector("#closeIdrSummaryButton"),
  idrSummaryHead: document.querySelector("#idrSummaryHead"),
  idrSummaryBody: document.querySelector("#idrSummaryBody"),
  idrSummaryHeadcount: document.querySelector("#idrSummaryHeadcount"),
  idrSummaryNotice: document.querySelector("#idrSummaryNotice"),
  idrSummaryFilterColumn: document.querySelector("#idrSummaryFilterColumn"),
  idrSummaryFilterValue: document.querySelector("#idrSummaryFilterValue"),
  idrSummaryAgingFilter: document.querySelector("#idrSummaryAgingFilter"),
  idrDashboardSummaries: document.querySelector("#idrDashboardSummaries"),
  idrDashboardSummaryNotice: document.querySelector("#idrDashboardSummaryNotice"),
  idrSummaryAreaFilter: document.querySelector("#idrSummaryAreaFilter"),
  idrCaseSummaryTable: document.querySelector("#idrCaseSummaryTable"),
  idrCaseSummaryBody: document.querySelector("#idrCaseSummaryBody"),
  idrAreaSummaryTable: document.querySelector("#idrAreaSummaryTable"),
  idrAreaSummaryBody: document.querySelector("#idrAreaSummaryBody"),
  closeMasterlistSummaryButton: document.querySelector("#closeMasterlistSummaryButton"),
  masterlistAttritionButton: document.querySelector("#masterlistAttritionButton"),
  masterlistAttritionView: document.querySelector("#masterlistAttritionView"),
  closeMasterlistAttritionButton: document.querySelector("#closeMasterlistAttritionButton"),
  masterlistAttritionNotice: document.querySelector("#masterlistAttritionNotice"),
  masterlistAttritionFromDate: document.querySelector("#masterlistAttritionFromDate"),
  masterlistAttritionToDate: document.querySelector("#masterlistAttritionToDate"),
  masterlistAttritionMonth: document.querySelector("#masterlistAttritionMonth"),
  masterlistAttritionYear: document.querySelector("#masterlistAttritionYear"),
  masterlistAttritionReason: document.querySelector("#masterlistAttritionReason"),
  masterlistAttritionTotal: document.querySelector("#masterlistAttritionTotal"),
  masterlistAttritionBody: document.querySelector("#masterlistAttritionBody"),
  activeMemberTotalHC: document.querySelector("#activeMemberTotalHC"),
  activeMemberMonth: document.querySelector("#activeMemberMonth"),
  activeMemberYear: document.querySelector("#activeMemberYear"),
  activeMemberReportBody: document.querySelector("#activeMemberReportBody"),
  inactiveMemberMonth: document.querySelector("#inactiveMemberMonth"),
  inactiveMemberYear: document.querySelector("#inactiveMemberYear"),
  inactiveMemberTotalHC: document.querySelector("#inactiveMemberTotalHC"),
  inactiveMemberReportBody: document.querySelector("#inactiveMemberReportBody"),
  tableCard: document.querySelector("#tableCard"),
  refreshButton: document.querySelector("#refreshButton"),
  refreshButtonLabel: document.querySelector("#refreshButtonLabel"),
  tableLoading: document.querySelector("#tableLoading"),
  tableLoadingLabel: document.querySelector("#tableLoadingLabel"),
  tableProgressPercent: document.querySelector("#tableProgressPercent"),
  tableProgressBar: document.querySelector("#tableProgressBar"),
  searchInput: document.querySelector("#searchInput"),
  idrYearFilterWrap: document.querySelector("#idrYearFilterWrap"),
  idrYearFilter: document.querySelector("#idrYearFilter"),
  attendanceSummaryButton: document.querySelector("#attendanceSummaryButton"),
  attendanceBackupButton: document.querySelector("#attendanceBackupButton"),
  attendanceViewArchivesButton: document.querySelector("#attendanceViewArchivesButton"),
  attendanceYearEndBackupNotice: document.querySelector("#attendanceYearEndBackupNotice"),
  attendanceArchiveExitButton: document.querySelector("#attendanceArchiveExitButton"),
  attendanceSummaryDialog: document.querySelector("#attendanceSummaryDialog"),
  attendanceSummaryFromDate: document.querySelector("#attendanceSummaryFromDate"),
  attendanceSummaryToDate: document.querySelector("#attendanceSummaryToDate"),
  closeAttendanceSummaryButton: document.querySelector("#closeAttendanceSummaryButton"),
  attendanceSummaryNotice: document.querySelector("#attendanceSummaryNotice"),
  attendanceSummaryBody: document.querySelector("#attendanceSummaryBody"),
  attendanceSummaryTotal: document.querySelector("#attendanceSummaryTotal"),
  attendanceSummaryDifference: document.querySelector("#attendanceSummaryDifference"),
  attendanceSummaryChart: document.querySelector("#attendanceSummaryChart"),
  attendanceSummaryMfr: document.querySelector("#attendanceSummaryMfr"),
  attendanceSummaryChartLegend: document.querySelector("#attendanceSummaryChartLegend"),
  tableAddButton: document.querySelector("#tableAddButton"),
  bulkDeleteLeaveButton: document.querySelector("#bulkDeleteLeaveButton"),
  mikaUploadButton: document.querySelector("#mikaUploadButton"),
  momCurrentMeetingSection: document.querySelector("#momCurrentMeetingSection"),
  momCurrentMeetingHead: document.querySelector("#momCurrentMeetingHead"),
  momCurrentMeetingBody: document.querySelector("#momCurrentMeetingBody"),
  momAddRowButton: document.querySelector("#momAddRowButton"),
  momSaveRowsButton: document.querySelector("#momSaveRowsButton"),
  rowDialog: document.querySelector("#rowDialog"),
  mikaUploadDialog: document.querySelector("#mikaUploadDialog"),
  mikaUploadForm: document.querySelector("#mikaUploadForm"),
  mikaUploadFile: document.querySelector("#mikaUploadFile"),
  mikaUploadFileName: document.querySelector("#mikaUploadFileName"),
  mikaUploadRowCount: document.querySelector("#mikaUploadRowCount"),
  mikaUploadMessage: document.querySelector("#mikaUploadMessage"),
  closeMikaUploadButton: document.querySelector("#closeMikaUploadButton"),
  cancelMikaUploadButton: document.querySelector("#cancelMikaUploadButton"),
  submitMikaUploadButton: document.querySelector("#submitMikaUploadButton"),
  rowForm: document.querySelector("#rowForm"),
  rowAddHeader: document.querySelector("#rowAddHeader"),
  rowEditHeader: document.querySelector("#rowEditHeader"),
  rowDialogTitle: document.querySelector("#rowDialogTitle"),
  rowEmployeeAvatar: document.querySelector("#rowEmployeeAvatar"),
  rowEmployeeName: document.querySelector("#rowEmployeeName"),
  rowEmployeeCode: document.querySelector("#rowEmployeeCode"),
  rowHelp: document.querySelector("#rowHelp"),
  rowFields: document.querySelector("#rowFields"),
  rowMessage: document.querySelector("#rowMessage"),
  saveRowButton: document.querySelector("#saveRowButton"),
  manageUsersLink: document.querySelector("#manageUsersLink"),
  logoutButton: document.querySelector("#logoutButton"),
  tableHead: document.querySelector("#tableHead"),
  tableBody: document.querySelector("#tableBody"),
  emptyState: document.querySelector("#emptyState"),
  dashboardLoadNotice: document.querySelector("#dashboardLoadNotice"),
  readOnlyNotice: document.querySelector("#readOnlyNotice"),
  totalCount: document.querySelector("#totalCount"),
  visibleCount: document.querySelector("#visibleCount"),
  totalCountLabel: document.querySelector("#totalCountLabel"),
  visibleCountLabel: document.querySelector("#visibleCountLabel"),
  totalCountCard: document.querySelector("#totalCountCard"),
  visibleCountCard: document.querySelector("#visibleCountCard"),
  areaHeadcountButton: document.querySelector("#areaHeadcountButton"),
  areaHeadcountDialog: document.querySelector("#areaHeadcountDialog"),
  closeAreaHeadcountDialogButton: document.querySelector("#closeAreaHeadcountDialogButton"),
  areaHeadcountChart: document.querySelector("#areaHeadcountChart"),
  areaHeadcountChartLegend: document.querySelector("#areaHeadcountChartLegend"),
  dashboardHeadcount: document.querySelector("#dashboardHeadcount"),
  dashboardHeadcountCard: document.querySelector("#dashboardHeadcountCard"),
  lastUpdatedCard: document.querySelector("#lastUpdatedCard"),
  lastUpdated: document.querySelector("#lastUpdated"),
  statsGrid: document.querySelector(".stats-grid"),
  statsGridAnchor: document.querySelector("#statsGridAnchor"),
  summaryToolbarLeft: document.querySelector(".summary-toolbar-left"),
  tableToolbarActions: document.querySelector(".table-toolbar-actions"),
  tardinessSummaryAction: document.querySelector("#tardinessSummaryAction"),
  tardinessSummaryButton: document.querySelector("#tardinessSummaryButton"),
  tardinessSummaryDialog: document.querySelector("#tardinessSummaryDialog"),
  tardinessSummaryDialogTitle: document.querySelector("#tardinessSummaryDialogTitle"),
  tableToolbar: document.querySelector(".table-toolbar"),
  closeTardinessSummaryButton: document.querySelector("#closeTardinessSummaryButton"),
  tardinessSummaryHead: document.querySelector("#tardinessSummaryHead"),
  tardinessSummaryBody: document.querySelector("#tardinessSummaryBody"),
  tardinessSummaryNotice: document.querySelector("#tardinessSummaryNotice"),
  tardinessAreaFilter: document.querySelector("#tardinessAreaFilter"),
  tardinessAreaFilterControl: document.querySelector("#tardinessAreaFilterControl"),
  tardinessOccurrenceFilter: document.querySelector("#tardinessOccurrenceFilter"),
  tardinessOccurrenceFilterControl: document.querySelector("#tardinessOccurrenceFilterControl"),
  absentEntryFilterBy: document.querySelector("#absentEntryFilterBy"),
  absentEntryFilterByControl: document.querySelector("#absentEntryFilterByControl"),
  absentEntryFilterValue: document.querySelector("#absentEntryFilterValue"),
  absentEntryFilterValueControl: document.querySelector("#absentEntryFilterValueControl"),
  absentEntryFilterValueTitle: document.querySelector("#absentEntryFilterValueTitle"),
  tardinessAreaDetailTitle: document.querySelector("#tardinessAreaDetailTitle"),
  tardinessAreaDetailSection: document.querySelector(".tardiness-area-detail"),
  tardinessAreaDetailHead: document.querySelector("#tardinessAreaDetailHead"),
  tardinessAreaDetailBody: document.querySelector("#tardinessAreaDetailBody"),
  tardinessAreaDetailNotice: document.querySelector("#tardinessAreaDetailNotice"),
  tardinessAddEntryButton: document.querySelector("#tardinessAddEntryButton"),
  tardinessUploadButton: document.querySelector("#tardinessUploadButton"),
  tardinessBackupButton: document.querySelector("#tardinessBackupButton"),
  tardinessViewArchivesButton: document.querySelector("#tardinessViewArchivesButton"),
  tardinessArchiveExitButton: document.querySelector("#tardinessArchiveExitButton"),
  tardinessArchiveDialog: document.querySelector("#tardinessArchiveDialog"),
  tardinessArchiveSelect: document.querySelector("#tardinessArchiveSelect"),
  tardinessArchiveStatus: document.querySelector("#tardinessArchiveStatus"),
  closeTardinessArchiveDialogButton: document.querySelector("#closeTardinessArchiveDialogButton"),
  tardinessArchiveTitle: document.querySelector("#tardinessArchiveTitle"),
  tardinessBackupProgressDialog: document.querySelector("#tardinessBackupProgressDialog"),
  tardinessBackupProgressTrack: document.querySelector(".tardiness-backup-progress-track"),
  tardinessBackupProgressBar: document.querySelector("#tardinessBackupProgressBar"),
  tardinessBackupProgressPercent: document.querySelector("#tardinessBackupProgressPercent"),
  tardinessBackupProgressMessage: document.querySelector("#tardinessBackupProgressMessage"),
  tardinessEntryDialog: document.querySelector("#tardinessEntryDialog"),
  tardinessEntryForm: document.querySelector("#tardinessEntryForm"),
  tardinessEntryEyebrow: document.querySelector("#tardinessEntryEyebrow"),
  tardinessEntryHelp: document.querySelector("#tardinessEntryHelp"),
  tardinessEntryFields: document.querySelector("#tardinessEntryFields"),
  tardinessEntryMessage: document.querySelector("#tardinessEntryMessage"),
  tardinessEntryCloseButton: document.querySelector("#tardinessEntryCloseButton"),
  tardinessEntryCancelButton: document.querySelector("#tardinessEntryCancelButton"),
  tardinessEntrySaveButton: document.querySelector("#tardinessEntrySaveButton"),
  tardinessEntryLateRange: document.querySelector("#tardinessEntryLateRange"),
  tardinessUploadDialog: document.querySelector("#tardinessUploadDialog"),
  tardinessUploadForm: document.querySelector("#tardinessUploadForm"),
  tardinessUploadDuplicateDialog: document.querySelector("#tardinessUploadDuplicateDialog"),
  tardinessUploadDuplicateSummary: document.querySelector("#tardinessUploadDuplicateSummary"),
  tardinessUploadDuplicateList: document.querySelector("#tardinessUploadDuplicateList"),
  tardinessUploadSuccessDialog: document.querySelector("#tardinessUploadSuccessDialog"),
  tardinessUploadSuccessStatus: document.querySelector("#tardinessUploadSuccessStatus"),
  tardinessUploadSuccessList: document.querySelector("#tardinessUploadSuccessList"),
  closeTardinessUploadSuccessButton: document.querySelector("#closeTardinessUploadSuccessButton"),
  doneTardinessUploadSuccessButton: document.querySelector("#doneTardinessUploadSuccessButton"),
  closeTardinessDuplicateReviewButton: document.querySelector("#closeTardinessDuplicateReviewButton"),
  cancelTardinessDuplicateReviewButton: document.querySelector("#cancelTardinessDuplicateReviewButton"),
  uploadSelectedTardinessRowsButton: document.querySelector("#uploadSelectedTardinessRowsButton"),
  tardinessUploadFile: document.querySelector("#tardinessUploadFile"),
  tardinessUploadFileName: document.querySelector("#tardinessUploadFileName"),
  tardinessUploadRowCount: document.querySelector("#tardinessUploadRowCount"),
  tardinessUploadMessage: document.querySelector("#tardinessUploadMessage"),
  closeTardinessUploadButton: document.querySelector("#closeTardinessUploadButton"),
  cancelTardinessUploadButton: document.querySelector("#cancelTardinessUploadButton"),
  submitTardinessUploadButton: document.querySelector("#submitTardinessUploadButton"),
  silReportPanel: document.querySelector("#silReportPanel"),
  silMonthSelect: document.querySelector("#silMonthSelect"),
  silYearSelect: document.querySelector("#silYearSelect"),
  silTotalAmount: document.querySelector("#silTotalAmount"),
  silReportHeadcount: document.querySelector("#silReportHeadcount"),
  reportsSilChartPanel: document.querySelector("#reportsSilChartPanel"),
  reportsSilMonthSelect: document.querySelector("#reportsSilMonthSelect"),
  reportsSilYearSelect: document.querySelector("#reportsSilYearSelect"),
  reportsSilChartNotice: document.querySelector("#reportsSilChartNotice"),
  reportsSilChart: document.querySelector("#reportsSilChart"),
  tableSearchWrap: document.querySelector("#tableSearchWrap"),
  attendanceToolbarHeadcount: document.querySelector("#attendanceToolbarHeadcount"),
  attendanceToolbarHeadcountValue: document.querySelector("#attendanceToolbarHeadcountValue"),
  momSummaryStats: document.querySelector("#momSummaryStats"),
  momSummaryTotal: document.querySelector("#momSummaryTotal"),
  momSummaryPending: document.querySelector("#momSummaryPending"),
  momSummaryPendingPercent: document.querySelector("#momSummaryPendingPercent"),
  momSummaryOngoing: document.querySelector("#momSummaryOngoing"),
  momSummaryOngoingPercent: document.querySelector("#momSummaryOngoingPercent"),
  momSummaryDone: document.querySelector("#momSummaryDone"),
  momSummaryAccomplishment: document.querySelector("#momSummaryAccomplishment"),
  momSummaryHeadcount: document.querySelector("#momSummaryHeadcount"),
  summaryReportButton: document.querySelector("#summaryReportButton"),
  summaryReportDialog: document.querySelector("#summaryReportDialog"),
  summaryReportDialogTitle: document.querySelector("#summaryReportDialogTitle"),
  summaryReportPanel: document.querySelector("#summaryReportPanel"),
  summaryReportLegendTitle: document.querySelector("#summaryReportLegendTitle"),
  momWeeklySummaryChartPanel: document.querySelector("#momWeeklySummaryChartPanel"),
  momWeeklySummaryChart: document.querySelector("#momWeeklySummaryChart"),
  momWeeklySummaryChartLegend: document.querySelector("#momWeeklySummaryChartLegend"),
  momWeeklySummaryFilters: document.querySelector("#momWeeklySummaryFilters"),
  momWeeklySummaryWeekFilter: document.querySelector("#momWeeklySummaryWeekFilter"),
  momWeeklySummaryStatusFilter: document.querySelector("#momWeeklySummaryStatusFilter"),
  closeSummaryReportButton: document.querySelector("#closeSummaryReportButton"),
  summaryReportHead: document.querySelector("#summaryReportHead"),
  summaryReportBody: document.querySelector("#summaryReportBody"),
  summaryReportLegend: document.querySelector("#summaryReportLegend"),
  summaryReportNotice: document.querySelector("#summaryReportNotice"),
  silPrintButton: document.querySelector("#silPrintButton"),
  silExcelButton: document.querySelector("#silExcelButton"),
  silPdfButton: document.querySelector("#silPdfButton"),
  connectionLabel: document.querySelector("#connectionLabel"),
  detailsDrawer: document.querySelector("#detailsDrawer"),
  detailsAvatar: document.querySelector("#detailsAvatar"),
  detailsTitle: document.querySelector("#detailsTitle"),
  detailsSubtitle: document.querySelector("#detailsSubtitle"),
  detailsFields: document.querySelector("#detailsFields"),
  editIdrStatusRemarksButton: document.querySelector("#editIdrStatusRemarksButton"),
  detailsEditActions: document.querySelector("#detailsEditActions"),
  cancelDetailsEditButton: document.querySelector("#cancelDetailsEditButton"),
  saveDetailsEditButton: document.querySelector("#saveDetailsEditButton"),
  closeDetailsDrawerButton: document.querySelector("#closeDetailsDrawerButton"),
  noticeDialog: document.querySelector("#noticeDialog"),
  noticeTitle: document.querySelector("#noticeTitle"),
  noticeMessage: document.querySelector("#noticeMessage"),
  dropdownOptionsDialog: document.querySelector("#dropdownOptionsDialog"),
  dropdownOptionsTitle: document.querySelector("#dropdownOptionsTitle"),
  dropdownOptionsDescription: document.querySelector("#dropdownOptionsDescription"),
  dropdownOptionsForm: document.querySelector("#dropdownOptionsForm"),
  dropdownOptionsInput: document.querySelector("#dropdownOptionsInput"),
  dropdownOptionsMessage: document.querySelector("#dropdownOptionsMessage"),
  dropdownOptionsList: document.querySelector("#dropdownOptionsList"),
  dropdownOptionsCount: document.querySelector("#dropdownOptionsCount"),
  addDropdownOptionButton: document.querySelector("#addDropdownOptionButton"),
  closeDropdownOptionsButton: document.querySelector("#closeDropdownOptionsButton"),
  doneDropdownOptionsButton: document.querySelector("#doneDropdownOptionsButton"),
  confirmDialog: document.querySelector("#confirmDialog"),
  confirmMessage: document.querySelector("#confirmMessage")
};

document.querySelectorAll('input[type="date"]').forEach((input) => {
  const label = input.closest("label");
  const labelText = label?.firstChild?.textContent?.trim() || "Date";
  attachFormattedDatePicker(input, labelText);
});

document.querySelectorAll("select[data-monitoring-entry-field]").forEach((select) => {
  const field = select.dataset.monitoringEntryField;
  const label = select.closest("label")?.firstChild?.textContent?.trim() || field;
  addDropdownOptionEditor(select, field, label);
});

renderSourceOptions();
els.connectionLabel.textContent = "Checking sign-in...";
window.setTimeout(checkForAppAssetUpdates, 2000);
window.addEventListener("online", checkForAppAssetUpdates);
window.addEventListener("focus", checkForAppAssetUpdates);
document.addEventListener("visibilitychange", () => {
  if (!document.hidden) checkForAppAssetUpdates();
});
window.setInterval(checkForAppAssetUpdates, 30 * 60 * 1000);
els.rowDialog.addEventListener("close", () => {
  state.editingRowSnapshot = null;
  state.editingRowNumber = null;
  applyPendingAppUpdate();
});
els.mikaUploadDialog.addEventListener("close", () => {
  state.mikaUploadReadToken += 1;
  state.readingMikaUpload = false;
  state.mikaUploadRows = null;
  updateCrudControls();
  applyPendingAppUpdate();
});
els.mikaUploadDialog.addEventListener("cancel", (event) => {
  if (state.savingMikaUpload) event.preventDefault();
});
els.tardinessUploadDialog.addEventListener("close", () => {
  state.tardinessUploadReadToken += 1;
  state.readingTardinessUpload = false;
  state.validatingTardinessUpload = false;
  state.tardinessUploadRows = null;
  state.tardinessUploadDuplicates = [];
  updateCrudControls();
  applyPendingAppUpdate();
});
els.tardinessUploadDialog.addEventListener("cancel", (event) => {
  if (state.savingTardinessUpload || state.validatingTardinessUpload) {
    event.preventDefault();
  }
});
els.tardinessUploadSuccessDialog.addEventListener("close", applyPendingAppUpdate);
els.tardinessArchiveDialog.addEventListener("close", () => {
  state.tardinessArchiveReadToken += 1;
  state.loadingTardinessArchives = false;
  updateCrudControls();
  applyPendingAppUpdate();
});
els.tardinessBackupProgressDialog.addEventListener("cancel", (event) => {
  if (state.savingTardinessBackup) event.preventDefault();
});
els.tardinessUploadDuplicateDialog.addEventListener("cancel", (event) => {
  if (state.savingTardinessUpload) event.preventDefault();
});
els.summaryReportDialog.addEventListener("close", applyPendingAppUpdate);
els.areaHeadcountDialog.addEventListener("close", applyPendingAppUpdate);
els.leaveSummaryDialog.addEventListener("close", applyPendingAppUpdate);
els.idrSummaryDialog.addEventListener("close", applyPendingAppUpdate);
els.attendanceSummaryDialog.addEventListener("close", applyPendingAppUpdate);
els.tardinessSummaryDialog.addEventListener("close", applyPendingAppUpdate);
els.tardinessEntryDialog.addEventListener("close", applyPendingAppUpdate);
els.tardinessEntryDialog.addEventListener("cancel", (event) => {
  if (state.savingTardinessEntry) event.preventDefault();
});
els.detailsDrawer.addEventListener("close", () => {
  state.tardinessEditRowIndex = null;
  state.tardinessEditRowSnapshot = null;
  state.tardinessEditEmpCode = null;
  state.absentDetailsRowIndex = null;
  state.absentEditRowIndex = null;
  state.idrDetailsRowIndex = null;
  state.idrEditRowIndex = null;
  state.idrEditRowSnapshot = null;
  state.idrEditEmpLoc = null;
  if (
    !state.savingTardinessRow &&
    !state.savingIdrRow &&
    !state.savingAbsentDetails
  ) {
    applyPendingAppUpdate();
  }
});
els.detailsDrawer.addEventListener("cancel", (event) => {
  if (
    state.savingTardinessRow ||
    state.savingIdrRow ||
    state.savingAbsentDetails
  ) event.preventDefault();
});
els.noticeDialog.addEventListener("close", applyPendingAppUpdate);
els.dropdownOptionsDialog.addEventListener("close", () => {
  state.dropdownOptionContext = null;
  state.savingDropdownOption = false;
  applyPendingAppUpdate();
});
els.dropdownOptionsDialog.addEventListener("cancel", (event) => {
  if (state.savingDropdownOption) event.preventDefault();
});
els.dropdownOptionsForm.addEventListener("submit", saveDropdownOption);
els.closeDropdownOptionsButton.addEventListener("click", closeDropdownOptionsDialog);
els.doneDropdownOptionsButton.addEventListener("click", closeDropdownOptionsDialog);
els.summaryReportButton.addEventListener("click", () => {
  if (dashboardKey(state.activeDashboard) === "dashboard 1") {
    renderMomWeeklySummary(getMomDashboardRows(state.rows), true);
  } else {
    renderSummaryReport(filteredRows());
  }
  els.summaryReportDialog.showModal();
});
els.momWeeklySummaryWeekFilter.addEventListener("change", () =>
  renderMomWeeklySummary(getMomDashboardRows(state.rows), false)
);
els.momWeeklySummaryStatusFilter.addEventListener("change", () =>
  renderMomWeeklySummary(getMomDashboardRows(state.rows), false)
);
els.leaveSummaryButton.addEventListener("click", () => {
  if (!isLeaveMonitoringSheet()) return;
  renderLeaveMonitoringSummary();
  els.leaveSummaryDialog.showModal();
});
els.closeLeaveSummaryButton.addEventListener("click", () =>
  els.leaveSummaryDialog.close()
);
els.areaHeadcountButton.addEventListener("click", () => {
  if (!hasManningAreaHeadcountColumns()) return;
  renderManningAreaHeadcountChart(filteredRows());
  els.areaHeadcountDialog.showModal();
});
els.closeAreaHeadcountDialogButton.addEventListener("click", () =>
  els.areaHeadcountDialog.close()
);
els.manningSectionSummaryTopButton.addEventListener("click", () => {
  openManningSectionSummaryPage();
});
els.manningSectionSummaryChartButton.addEventListener("click", () => {
  const showChart = els.manningSectionSummaryChartView.classList.contains("hidden");
  els.manningSectionSummaryChartView.classList.toggle("hidden", !showChart);
  els.manningSectionSummaryTableView.classList.toggle("hidden", showChart);
  els.manningSectionSummaryChartButton.textContent =
    showChart ? "SHOW TABLE" : "SHOW CHART";
  els.manningSectionSummaryChartButton.setAttribute(
    "aria-pressed",
    String(showChart),
  );
});
els.closeManningSectionSummaryButton.addEventListener("click", () =>
  closeManningSectionSummaryPage()
);
els.masterlistSummaryButton.addEventListener("click", async () => {
  if (!isMasterlistTemplateSheet()) return;
  state.masterlistAttritionOpen = false;
  state.masterlistSummaryOpen = true;
  updateMemberReportVisibility();
  await loadMemberReportSeparatedSheet();
  renderTable();
});
els.closeMasterlistSummaryButton.addEventListener("click", () => {
  state.masterlistSummaryOpen = false;
  renderTable();
});
els.masterlistAttritionButton.addEventListener("click", async () => {
  if (!isMasterlistTemplateSheet()) return;
  state.masterlistSummaryOpen = false;
  state.masterlistAttritionOpen = true;
  updateMemberReportVisibility();
  await loadMemberReportSeparatedSheet();
  renderTable();
});
els.closeMasterlistAttritionButton.addEventListener("click", () => {
  state.masterlistAttritionOpen = false;
  renderTable();
});
[
  els.masterlistAttritionFromDate,
  els.masterlistAttritionToDate,
  els.masterlistAttritionMonth,
  els.masterlistAttritionYear,
  els.masterlistAttritionReason,
].forEach((filter) => filter.addEventListener("change", renderTable));
els.closeSummaryReportButton.addEventListener("click", () =>
  els.summaryReportDialog.close()
);
els.attendanceSummaryButton.addEventListener("click", () => {
  if (!isAttendanceDashboard() || state.isAttendanceSummaryLoading) return;
  initializeAttendanceSummaryDateRange();
  els.attendanceSummaryDialog.showModal();
  loadAttendanceSummary();
});
els.attendanceBackupButton.addEventListener("click", backupTardinessData);
els.attendanceViewArchivesButton.addEventListener("click", openTardinessArchives);
els.attendanceArchiveExitButton.addEventListener("click", exitTardinessArchiveView);
els.closeAttendanceSummaryButton.addEventListener("click", () =>
  els.attendanceSummaryDialog.close()
);
[
  els.attendanceSummaryFromDate,
  els.attendanceSummaryToDate,
].forEach((input) => input.addEventListener("change", () => {
  if (els.attendanceSummaryDialog.open) loadAttendanceSummary();
}));
els.mfrFromDateFilter.addEventListener("change", renderMfrReport);
els.mfrToDateFilter.addEventListener("change", renderMfrReport);
els.mfrRefreshButton.addEventListener("click", () => {
  if (dashboardKey(state.activeDashboard) === "mfr") {
    loadMfrAttendanceData();
  }
});
els.mfrWeeklyMonthFilter.addEventListener("change", () => {
  updateMfrWeeklyWeekOptions();
  renderMfrWeeklyReport();
  renderMfrMonthlyReport();
});
els.mfrWeeklyWeekFilter.addEventListener("change", renderMfrWeeklyReport);
els.mfrWeeklyRefreshButton.addEventListener("click", () => {
  if (dashboardKey(state.activeDashboard) === "mfr dashboard") {
    loadMfrWeeklyDashboard(true);
  }
});
els.mfrReportPreviousButton.addEventListener("click", () => {
  setMfrReportSlide(0);
  els.mfrReportNextButton.focus();
});
els.mfrReportNextButton.addEventListener("click", () => {
  setMfrReportSlide(1);
  els.mfrReportPreviousButton.focus();
});
setMfrReportSlide(state.mfrReportSlide);
els.tardinessSummaryButton.addEventListener("click", () => {
  renderTardinessSummary(filteredRows());
  els.tardinessSummaryDialog.showModal();
});
els.tardinessAreaFilter.addEventListener("change", () =>
  renderTardinessAreaDetails(state.tardinessSummaryRows)
);
els.tardinessOccurrenceFilter.addEventListener("change", () =>
  renderTardinessAreaDetails(state.tardinessSummaryRows)
);
els.absentEntryFilterBy.addEventListener("change", () => {
  els.absentEntryFilterValue.value = "__ALL__";
  renderAbsentEntryList(state.tardinessSummaryRows);
});
els.absentEntryFilterValue.addEventListener("change", () =>
  renderAbsentEntryList(state.tardinessSummaryRows)
);
els.closeTardinessSummaryButton.addEventListener("click", () =>
  els.tardinessSummaryDialog.close()
);
els.tardinessAddEntryButton.addEventListener("click", openTardinessEntryDialog);
els.tardinessUploadButton.addEventListener("click", openTardinessUploadDialog);
els.tardinessBackupButton.addEventListener("click", backupTardinessData);
els.tardinessViewArchivesButton.addEventListener("click", openTardinessArchives);
els.tardinessArchiveSelect.addEventListener("change", loadTardinessArchiveValues);
els.tardinessArchiveExitButton.addEventListener("click", exitTardinessArchiveView);
els.closeTardinessArchiveDialogButton.addEventListener("click", () =>
  els.tardinessArchiveDialog.close()
);
els.tardinessUploadForm.addEventListener("submit", validateTardinessUpload);
els.tardinessUploadFile.addEventListener("change", updateTardinessUploadPreview);
els.closeTardinessDuplicateReviewButton.addEventListener("click", () =>
  els.tardinessUploadDuplicateDialog.close()
);

function exitTardinessArchiveView() {
  if (!state.tardinessArchiveMode) return;
  state.tardinessArchiveMode = false;
  state.tardinessArchiveName = "";
  if (isAttendanceDashboard()) {
    els.attendanceFromDate.value = "";
    els.attendanceToDate.value = "";
    syncFormattedDatePicker(els.attendanceFromDate);
    syncFormattedDatePicker(els.attendanceToDate);
  }
  els.dashboardTitle.textContent = dashboardTitle(state.activeDashboard);
  updateCrudControls();
  refreshSpreadsheet();
}
els.cancelTardinessDuplicateReviewButton.addEventListener("click", () =>
  els.tardinessUploadDuplicateDialog.close()
);
els.uploadSelectedTardinessRowsButton.addEventListener(
  "click",
  saveTardinessUpload,
);
els.closeTardinessUploadSuccessButton.addEventListener("click", () =>
  els.tardinessUploadSuccessDialog.close()
);
els.doneTardinessUploadSuccessButton.addEventListener("click", () =>
  els.tardinessUploadSuccessDialog.close()
);
els.closeTardinessUploadButton.addEventListener("click", () =>
  els.tardinessUploadDialog.close()
);
els.cancelTardinessUploadButton.addEventListener("click", () =>
  els.tardinessUploadDialog.close()
);
els.tardinessEntryForm.addEventListener("submit", saveTardinessEntry);
els.tardinessEntryCloseButton.addEventListener("click", () =>
  els.tardinessEntryDialog.close()
);
els.tardinessEntryCancelButton.addEventListener("click", () =>
  els.tardinessEntryDialog.close()
);
els.tardinessEntryFields.addEventListener("input", (event) => {
  if (!(event.target instanceof HTMLInputElement)) return;
  const field = event.target.dataset.monitoringEntryField;
  if (!field) return;
  if (event.target.type !== "date") {
    event.target.value = event.target.value.toUpperCase();
  }
  if (field === "empcode") {
    scheduleTardinessEmployeeLookup(event.target.value);
  } else if (field === "label" && !isAbsentMonitoringDashboard()) {
    updateTardinessEntryLateRange();
  }
});
els.tardinessEntryFields.addEventListener("change", (event) => {
  if (
    event.target instanceof HTMLSelectElement &&
    event.target.dataset.monitoringEntryField
  ) {
    event.target.value = event.target.value.toUpperCase();
  }
});
els.sourceSelect.addEventListener("change", () => selectSource(els.sourceSelect.value));
els.sheetSelect.addEventListener("change", () => selectSheet(els.sheetSelect.value));
els.attendanceFromDate.addEventListener("change", () => {
  syncFormattedDatePicker(els.attendanceFromDate);
  renderTable();
});
els.attendanceToDate.addEventListener("change", () => {
  syncFormattedDatePicker(els.attendanceToDate);
  renderTable();
});
[
  els.absentAttendanceFromDate,
  els.absentAttendanceToDate,
].forEach((input) => input.addEventListener("change", () => {
  syncFormattedDatePicker(input);
  updateAbsentAttendanceNotice();
  renderTable();
}));
document.addEventListener("input", (event) => {
  if (!(event.target instanceof HTMLInputElement)) return;
  if (
    ["text", "search", "tel", "url"].includes(event.target.type) &&
    !event.target.readOnly &&
    event.target !== els.searchInput
  ) {
    const start = event.target.selectionStart;
    const end = event.target.selectionEnd;
    event.target.value = event.target.value.toUpperCase();
    if (typeof start === "number" && typeof end === "number") {
      event.target.setSelectionRange(start, end);
    }
  }
});
els.momWeekFilter.addEventListener("change", () => {
  state.momWeekFilterManuallySelected = true;
  renderTable();
});
els.monitoringWeekFilter.addEventListener("change", () => {
  state.monitoringWeekFilterManuallySelected = true;
  els.monitoringDateFilter.value = "";
  updateMonitoringDateFilterBounds();
  renderTable();
});
els.monitoringDateFilter.addEventListener("change", () => {
  syncFormattedDatePicker(els.monitoringDateFilter);
  renderTable();
});
els.momAddRowButton.addEventListener("click", addMomDraftRow);
els.momSaveRowsButton.addEventListener("click", saveMomDraftRows);
els.reportsFromDate.addEventListener("change", renderTable);
els.reportsToDate.addEventListener("change", renderTable);
els.sectionFilterSelect.addEventListener("change", renderTable);
els.activeMemberMonth.addEventListener("change", renderTable);
els.activeMemberYear.addEventListener("change", renderTable);
els.inactiveMemberMonth.addEventListener("change", renderTable);
els.inactiveMemberYear.addEventListener("change", renderTable);
els.dashboardNav.addEventListener("click", (event) => {
  if (!(event.target instanceof Element)) return;
  const button = event.target.closest("button[data-dashboard]");
  if (button) selectDashboardView(button.dataset.dashboard);
});
selectDashboardView("manning");
els.refreshButton.addEventListener("click", refreshSpreadsheet);
els.searchInput.addEventListener("input", () => {
  cancelScheduledSearchRender();
  state.searchRenderTimer = window.setTimeout(() => {
    state.searchRenderTimer = null;
    renderTable();
  }, 120);
});
els.idrYearFilter.addEventListener("change", renderTable);
els.silMonthSelect.addEventListener("change", renderTable);
els.silYearSelect.addEventListener("change", renderTable);
els.reportsSilMonthSelect.addEventListener("change", renderTable);
els.reportsSilYearSelect.addEventListener("change", renderTable);
els.silPrintButton.addEventListener("click", () => printSilReport());
els.silExcelButton.addEventListener("click", downloadSilExcel);
els.silPdfButton.addEventListener("click", () => printSilReport());
els.idrSummaryAreaFilter.addEventListener("change", () => {
  renderIdrDashboardSummaries();
  renderIdrSummary(filteredRows());
});
els.idrSummaryFilterColumn.addEventListener("change", () => {
  els.idrSummaryFilterValue.value = "__ALL__";
  renderIdrSummary(filteredRows());
});
els.idrSummaryFilterValue.addEventListener("change", () =>
  renderIdrSummary(filteredRows())
);
els.idrSummaryAgingFilter.addEventListener("change", () =>
  renderIdrSummary(filteredRows())
);
els.tableAddButton.addEventListener("click", () => openRowDialog());
els.bulkDeleteLeaveButton.addEventListener("click", deleteSelectedLeaveRows);
els.idrQualifyButton.addEventListener("click", () => {
  els.qualifySearchInput.value = "";
  els.qualifyDialog.showModal();
  void loadQualifyRecords();
});
els.idrQualifyManualButton.addEventListener("click", () => {
  els.qualifyManualSearchInput.value = "";
  els.qualifyManualDialog.showModal();
  void loadQualifyManualRecords();
});
els.closeQualifyManualButton.addEventListener("click", () =>
  els.qualifyManualDialog.close()
);
els.qualifyManualDialog.addEventListener("close", applyPendingAppUpdate);
els.qualifyManualSearchInput.addEventListener("input", () =>
  renderQualifyManualRecords()
);
els.qualifyManualNewButton.addEventListener("click", openQualifyManualEntry);
els.qualifyManualRefreshButton.addEventListener("click", () =>
  loadQualifyManualRecords()
);
els.qualifyManualSummaryButton.addEventListener("click", () =>
  openQualifyManualSummary()
);
els.closeQualifyManualEntryButton.addEventListener("click", closeQualifyManualEntry);
els.cancelQualifyManualEntryButton.addEventListener("click", closeQualifyManualEntry);
els.qualifyManualEntryForm.addEventListener("submit", saveQualifyManualEntry);
els.qualifyManualEmpCode.addEventListener("input", () => {
  els.qualifyManualEmpCode.value = els.qualifyManualEmpCode.value.toUpperCase();
  void lookupQualifyManualEmployee();
});
addDropdownOptionEditor(
  els.qualifyManualViolation,
  "violation",
  "VIOLATION",
);
els.qualifyManualViolation.addEventListener("change", updateQualifyManualCalculations);
els.qualifyManualIncidentDate.addEventListener("change", updateQualifyManualCalculations);
els.idrSummaryButton.addEventListener("click", () => {
  if (!isIdrSheet()) return;
  renderIdrDashboardSummaries();
  renderIdrSummary(filteredRows());
  els.idrSummaryDialog.showModal();
});
els.closeQualifyButton.addEventListener("click", () =>
  els.qualifyDialog.close()
);
els.qualifyDialog.addEventListener("close", applyPendingAppUpdate);
els.qualifySearchInput.addEventListener("input", () =>
  renderQualifyRecords()
);
els.qualifySummaryButton.addEventListener("click", () => {
  openQualifySummaryReport();
});
els.closeQualifySummaryButton.addEventListener("click", () =>
  els.qualifySummaryDialog.close()
);
els.qualifySummaryDialog.addEventListener("close", () => {
  applyPendingAppUpdate();
});
els.closeIdrSummaryButton.addEventListener("click", () =>
  els.idrSummaryDialog.close()
);
els.mikaUploadButton.addEventListener("click", openMikaUploadDialog);
els.mikaUploadForm.addEventListener("submit", saveMikaUpload);
els.mikaUploadFile.addEventListener("change", updateMikaUploadPreview);
els.closeMikaUploadButton.addEventListener("click", closeMikaUploadDialog);
els.cancelMikaUploadButton.addEventListener("click", closeMikaUploadDialog);
els.rowForm.addEventListener("submit", saveRow);
els.rowFields.addEventListener("input", (event) => {
  if (
    event.target instanceof HTMLInputElement &&
    !isLeaveMonitoringSheet() &&
    (
      event.target.dataset.field === "empcode" ||
      (isIdrSheet() && event.target.dataset.field === "emploc")
    )
  ) {
    event.target.value = event.target.value.toUpperCase();
    event.target.removeAttribute("aria-invalid");
    scheduleRowEmployeeLookup(event.target);
  }
});
els.rowFields.addEventListener("focusout", (event) => {
  const control = event.target;
  if (
    !(control instanceof HTMLInputElement) ||
    control.dataset.field !== "empcode" ||
    state.editingEmpCode !== null
  ) return;
  const value = control.value.trim();
  if (!duplicateEmployeeCodeExists(value)) return;
  showDuplicateEmployeeCodeNotice(control, value);
  clearDuplicateEmployeeCode(control);
});
document.querySelector("#cancelRowButton").addEventListener("click", () => els.rowDialog.close());
document.querySelector("#closeRowDialogButton").addEventListener("click", () => els.rowDialog.close());
document.querySelector("#closeRowEditDialogButton").addEventListener("click", () => els.rowDialog.close());
els.closeDetailsDrawerButton.addEventListener("click", () => els.detailsDrawer.close());
els.cancelDetailsEditButton.addEventListener("click", () => els.detailsDrawer.close());
els.editIdrStatusRemarksButton.addEventListener("click", () => {
  if (isAbsentMonitoringDashboard()) {
    openAbsentDetailsEditDrawer();
  } else {
    openIdrStatusRemarksEditDrawer();
  }
});
els.saveDetailsEditButton.addEventListener("click", () => {
  if (Number.isInteger(state.absentEditRowIndex)) {
    saveAbsentDetails();
  } else if (Number.isInteger(state.idrEditRowIndex)) {
    saveIdrStatusRemarks();
  } else {
    saveTardinessRow();
  }
});
els.changePasswordButton.addEventListener("click", openChangePasswordDialog);
els.changePasswordForm.addEventListener("submit", changeOwnPassword);
els.closeChangePasswordButton.addEventListener("click", () =>
  els.changePasswordDialog.close()
);
els.cancelChangePasswordButton.addEventListener("click", () =>
  els.changePasswordDialog.close()
);
els.changePasswordDialog.addEventListener("close", applyPendingAppUpdate);
els.logoutButton.addEventListener("click", signOut);
els.leaveApprovalNotificationsButton.addEventListener("click", async () => {
  const refreshed = await refreshLeaveApprovalNotifications();
  if (refreshed || state.leaveApprovalNotificationsLoaded) {
    renderLeaveApprovalNotifications();
    if (!refreshed) {
      els.leaveApprovalNotificationsNotice.textContent =
        "Could not refresh notifications. Showing the last loaded requests.";
    }
  }
  if (!els.leaveApprovalNotificationsDialog.open) {
    els.leaveApprovalNotificationsDialog.showModal();
  }
});
els.closeLeaveApprovalNotificationsButton.addEventListener("click", () =>
  els.leaveApprovalNotificationsDialog.close()
);
els.leaveApprovalNotificationsDialog.addEventListener("close", applyPendingAppUpdate);
els.openLeaveApprovalDashboardButton.addEventListener("click", async () => {
  const leaveMonitoringAssigned = state.sources.some(
    (source) => dashboardKey(source.category) === "leave monitoring",
  );
  if (!leaveMonitoringAssigned) {
    els.leaveApprovalNotificationsDialog.close();
    showNoticeModal(
      "Leave Monitoring is not assigned to your account. Ask an administrator to assign it so you can review these requests.",
    );
    return;
  }

  els.leaveApprovalNotificationsDialog.close();
  selectDashboardView("leave monitoring");
});

window.MADAM_AUTH_READY.then(async (auth) => {
  if (!auth) return;
  state.user = auth.user;
  state.profile = auth.profile;
  void invokeApi("dashboardEditQueueWake").then((result) => {
    if (result.failedCount > 0) {
      toast(
        `${result.failedCount} queued edit(s) could not be saved. ${result.lastError || ""}`,
      );
    }
    if (result.pendingQueueIds?.length) {
      void resumePendingDashboardEdits(result.pendingQueueIds);
    }
  }).catch((error) => {
    console.error("Could not resume queued dashboard edits:", error);
  });
  updateUserGreeting();
  els.connectionLabel.textContent = `Signed in: ${auth.profile.username}`;
  if (auth.profile.role === "master_admin") {
    els.manageUsersLink.classList.remove("hidden");
  }
  await loadAssignedDashboard();
  if (auth.profile.role === "master_admin") {
    await refreshLeaveApprovalNotifications(true);
    state.leaveApprovalNotificationTimer = window.setInterval(() => {
      if (!document.hidden) void refreshLeaveApprovalNotifications(true);
    }, 30 * 1000);
  }
}).catch((error) => {
  console.error("Dashboard initialization failed:", error);
  toast(error.message || "Could not load your dashboard.");
});

document.addEventListener("visibilitychange", () => {
  if (!document.hidden) {
    updateUserGreeting();
    void refreshLeaveApprovalNotifications(true);
  }
});

function updateUserGreeting() {
  const username = String(state.profile?.username || "").trim();
  if (!username) return;

  const hour = new Date().getHours();
  const greeting = hour < 12
    ? "Good Morning"
    : hour < 18
      ? "Good Afternoon"
      : "Good Evening";
  const displayName = username
    .toLowerCase()
    .split(/[._-]+/)
    .filter(Boolean)
    .map((part) => part.charAt(0).toUpperCase() + part.slice(1))
    .join(" ");
  els.userGreeting.textContent = `${greeting}, ${displayName}`;
}

async function refreshLeaveApprovalNotifications(announce = false) {
  if (
    state.profile?.role !== "master_admin" ||
    state.leaveApprovalNotificationsLoading
  ) return false;

  state.leaveApprovalNotificationsLoading = true;
  try {
    const result = await invokeApi("leaveApprovalNotifications");
    const notifications = Array.isArray(result.notifications)
      ? result.notifications
      : [];
    const previousIds = new Set(
      state.leaveApprovalNotifications.map(({ id }) => id),
    );
    const pendingCount = Number(result.pendingCount) || 0;
    const hasNewNotification = state.leaveApprovalNotificationsLoaded
      ? notifications.some(({ id }) => !previousIds.has(id))
      : pendingCount > 0;
    state.leaveApprovalNotifications = notifications;
    state.leaveApprovalNotificationsLoaded = true;
    state.leaveApprovalPendingCount = pendingCount;
    els.leaveApprovalNotificationsCount.textContent = String(pendingCount);
    els.leaveApprovalNotificationsButton.classList.toggle(
      "hidden",
      pendingCount === 0,
    );
    els.leaveApprovalNotificationsButton.classList.toggle(
      "has-pending",
      pendingCount > 0,
    );
    els.leaveApprovalNotificationsButton.setAttribute(
      "aria-label",
      `${pendingCount} pending leave approval${pendingCount === 1 ? "" : "s"}`,
    );
    els.leaveApprovalNotificationsButton.title =
      `${pendingCount} pending leave approval${pendingCount === 1 ? "" : "s"}. Select to see more.`;
    renderLeaveApprovalNotifications();
    if (announce && hasNewNotification && !els.leaveApprovalNotificationsDialog.open) {
      toast(
        `${pendingCount} leave request${pendingCount === 1 ? "" : "s"} pending approval.`,
      );
    }
    return true;
  } catch (error) {
    console.error("Could not load leave approval notifications:", error);
    els.leaveApprovalNotificationsButton.title =
      "Could not load leave approval notifications.";
    els.leaveApprovalNotificationsNotice.textContent =
      "Notifications could not be loaded. Please try again.";
    return false;
  } finally {
    state.leaveApprovalNotificationsLoading = false;
  }
}

function renderLeaveApprovalNotifications() {
  const notifications = state.leaveApprovalNotifications;
  els.leaveApprovalNotificationsList.replaceChildren();
  if (!notifications.length) {
    els.leaveApprovalNotificationsNotice.textContent =
      "There are no pending leave approval requests.";
    return;
  }

  els.leaveApprovalNotificationsNotice.textContent = state.leaveApprovalPendingCount >
      notifications.length
    ? `Showing the latest ${notifications.length} of ${state.leaveApprovalPendingCount} pending requests.`
    : "These leave requests are waiting for approval.";
  for (const notification of notifications) {
    const item = document.createElement("li");
    const employee = document.createElement("strong");
    employee.textContent = notification.employee_name || "Unknown employee";
    const details = document.createElement("span");
    const leaveStart = new Date(`${notification.leave_start}T00:00:00`);
    const leaveDate = Number.isNaN(leaveStart.getTime())
      ? notification.leave_start
      : leaveStart.toLocaleDateString();
    details.textContent =
      `${notification.employee_code} · ${notification.leave_type} · Starts ${leaveDate}`;
    const submitted = document.createElement("time");
    const createdAt = new Date(notification.created_at);
    submitted.textContent = Number.isNaN(createdAt.getTime())
      ? ""
      : `Submitted ${createdAt.toLocaleString()}`;
    item.append(employee, details, submitted);
    els.leaveApprovalNotificationsList.appendChild(item);
  }
}

function getActiveSource() {
  return state.sources.find((source) =>
    source.category === state.activeCategory &&
    source.spreadsheetId === state.spreadsheetId
  );
}

function sourceOptionValue(source) {
  return JSON.stringify([source.category, source.spreadsheetId]);
}

function dashboardKey(category) {
  return String(category ?? "").trim().toLowerCase();
}

function updateDashboardNavigationAccess() {
  const isMasterAdmin = state.profile?.role === "master_admin";
  const assignedDashboards = new Set(
    state.sources.map((source) => dashboardKey(source.category)),
  );
  const visibleButtons = [];
  els.dashboardNav.querySelectorAll("button[data-dashboard]").forEach((button) => {
    const isAssigned = isMasterAdmin ||
      assignedDashboards.has(dashboardKey(button.dataset.dashboard));
    button.classList.toggle("hidden", !isAssigned);
    if (isAssigned) visibleButtons.push(button);
  });
  return visibleButtons;
}

function getMomDateColumnIndex() {
  return findMemberReportColumnIndex(state.headers, ["DATE/WEEK", "DATE"]);
}

function getMomEditableColumnIndexes() {
  const indexes = MOM_EDITABLE_HEADERS.map((header) =>
    findMemberReportColumnIndex(state.headers, [header])
  );
  return indexes.every((index) => index >= 0) ? indexes : null;
}

function isMomHeaderRow(row) {
  const labels = new Set((row || []).map((cell) => normalizeHeader(cell)));
  return MOM_EDITABLE_HEADERS.every((header) =>
    labels.has(normalizeHeader(header))
  );
}

function isMomCurrentMeetingMarkerRow(row) {
  if (isMomHeaderRow(row)) return true;
  const indexes = getMomEditableColumnIndexes();
  return Boolean(
    indexes &&
      String(row[indexes[0]] ?? "") === " " &&
      indexes.slice(1).every((index) => !String(row[index] ?? "").trim()),
  );
}

function getMomDateForRow(row, rowIndex, dateIndex) {
  const rawRow = state.rawRows[state.rowNumbers[rowIndex] - 1] || [];
  const dateValue = String(row[dateIndex] ?? "").trim() ||
    rawRow[dateIndex];
  const date = parseDashboardDate(dateValue, rawRow[dateIndex]) ||
    parseMomDateFromWeekLabel(dateValue);
  return date ? date.toISOString().slice(0, 10) : "";
}

function getMomWeekNumberForRow(row, rowIndex, dateIndex) {
  const rawRow = state.rawRows[state.rowNumbers[rowIndex] - 1] || [];
  const dateValue = String(row[dateIndex] ?? "").trim();
  const cellText = `${dateValue} ${typeof rawRow[dateIndex] === "string" ? rawRow[dateIndex] : ""}`;
  const match = /\bweek\s*0*(\d{1,2})\b/i.exec(cellText);
  return match ? Number(match[1]) : null;
}

function parseMomDateFromWeekLabel(value) {
  const text = String(value ?? "").trim();
  const match = /\b(?:January|February|March|April|May|June|July|August|September|October|November|December)\s+\d{1,2},?\s+\d{4}\b|\b\d{1,2}\s+(?:January|February|March|April|May|June|July|August|September|October|November|December)\s+\d{4}\b|\b\d{4}[-/.]\d{1,2}[-/.]\d{1,2}\b|\b\d{1,2}[/. -]\d{1,2}[/. -]\d{4}\b/i.exec(text);
  return match ? parseDashboardDate(match[0]) : null;
}

function updateMomWeekOptions() {
  if (dashboardKey(state.activeDashboard) !== "dashboard 1") return;
  const dateIndex = getMomDateColumnIndex();
  const selectedDate = els.momWeekFilter.value;
  const dates = new Map();
  if (dateIndex >= 0) {
    state.rows.forEach((row, index) => {
      if (
        state.momCurrentMeetingStartRowNumber &&
        state.rowNumbers[index] >= state.momCurrentMeetingStartRowNumber
      ) return;
      const date = getMomDateForRow(row, index, dateIndex);
      if (!date) return;
      const weekNumber = getMomWeekNumberForRow(row, index, dateIndex);
      const entry = dates.get(date);
      if (!entry) {
        dates.set(date, { date, weekNumber });
      } else if (entry.weekNumber === null && weekNumber !== null) {
        entry.weekNumber = weekNumber;
      }
    });
  }
  const weekEntries = [...dates.values()];
  const placeholder = document.createElement("option");
  placeholder.value = "";
  placeholder.textContent = weekEntries.length ? "All weeks" : "No weeks available";
  els.momWeekFilter.replaceChildren(placeholder);
  weekEntries.forEach(({ date, weekNumber }, index) => {
    const parsedDate = parseDashboardDate(date, date);
    const dateLabel = parsedDate
      ? formatDashboardDate(parsedDate)
      : date;
    const option = document.createElement("option");
    option.value = date;
    option.textContent = `WEEK ${String(weekNumber ?? index + 1).padStart(2, "0")} - ${dateLabel}`;
    els.momWeekFilter.appendChild(option);
  });
  els.momWeekFilter.disabled = !weekEntries.length;
  const keepSelection = state.momWeekFilterManuallySelected &&
    (!selectedDate || dates.has(selectedDate));
  const latestDate = weekEntries.reduce(
    (latest, entry) => entry.date > latest ? entry.date : latest,
    "",
  );
  els.momWeekFilter.value = keepSelection
    ? selectedDate
    : latestDate;
  if (!keepSelection) state.momWeekFilterManuallySelected = false;
}

function resetMonitoringDateFilters() {
  state.monitoringWeekFilterManuallySelected = false;
  els.monitoringWeekFilter.value = "";
  els.monitoringDateFilter.value = "";
  els.monitoringDateFilter.min = "";
  els.monitoringDateFilter.max = "";
  els.monitoringWeekFilter.disabled = true;
  els.monitoringDateFilter.disabled = true;
  syncFormattedDatePicker(els.monitoringDateFilter);
}

function getMonitoringWeekEntries() {
  const weekIndex = getTardinessColumnIndex(["WEEK"]);
  const dateIndex = getTardinessColumnIndex(["DATE"]);
  if (weekIndex < 0 || dateIndex < 0) return [];

  const entries = new Map();
  state.rows.forEach((row, index) => {
    const weekLabel = String(row[weekIndex] ?? "").trim();
    const rawRow = state.rawRows[state.rowNumbers[index] - 1] || [];
    const date = parseDashboardDate(row[dateIndex], rawRow[dateIndex]);
    if (!weekLabel || !date) return;

    const isoDate = date.toISOString().slice(0, 10);
    const year = date.getUTCFullYear();
    const key = `${year}|${normalizeHeader(weekLabel)}`;
    let entry = entries.get(key);
    if (!entry) {
      entry = { key, year, weekLabel, dates: new Set(), latestDate: isoDate };
      entries.set(key, entry);
    }
    entry.dates.add(isoDate);
    if (isoDate > entry.latestDate) entry.latestDate = isoDate;
  });

  return [...entries.values()].sort((first, second) =>
    second.latestDate.localeCompare(first.latestDate)
  );
}

function updateMonitoringWeekOptions() {
  if (!isTardinessSummaryDashboard()) return;

  const selectedWeek = els.monitoringWeekFilter.value;
  const selectedDate = els.monitoringDateFilter.value;
  const entries = getMonitoringWeekEntries();
  const placeholder = document.createElement("option");
  placeholder.value = "";
  placeholder.textContent = "All weeks";
  els.monitoringWeekFilter.replaceChildren(placeholder);
  entries.forEach((entry) => {
    const option = document.createElement("option");
    option.value = entry.key;
    option.textContent = `${entry.weekLabel.toUpperCase()} — ${entry.year}`;
    els.monitoringWeekFilter.appendChild(option);
  });
  els.monitoringWeekFilter.disabled = !entries.length;

  if (!entries.length) {
    resetMonitoringDateFilters();
    return;
  }

  const keepSelection = state.monitoringWeekFilterManuallySelected &&
    (!selectedWeek || entries.some((entry) => entry.key === selectedWeek));
  els.monitoringWeekFilter.value = keepSelection ? selectedWeek : "";
  if (!keepSelection) state.monitoringWeekFilterManuallySelected = false;
  updateMonitoringDateFilterBounds(selectedDate);
}

function updateMonitoringDateFilterBounds(previousDate = "") {
  const entries = getMonitoringWeekEntries();
  const entry = entries.find(
    (item) => item.key === els.monitoringWeekFilter.value,
  );
  const dates = [...new Set(
    entry
      ? [...entry.dates]
      : entries.flatMap((item) => [...item.dates]),
  )].sort();
  els.monitoringDateFilter.min = dates[0] || "";
  els.monitoringDateFilter.max = dates[dates.length - 1] || "";
  els.monitoringDateFilter.disabled = !dates.length;
  els.monitoringDateFilter.value = dates.includes(previousDate)
    ? previousDate
    : "";
  syncFormattedDatePicker(els.monitoringDateFilter);
}

function dashboardTitle(dashboard) {
  return BUILT_IN_DASHBOARD_TITLES[dashboard] ||
    dashboard;
}

function isDataDashboard(dashboard) {
  return dashboard === "manning" || dashboard === "masterlist" ||
    dashboard === "leave monitoring" ||
    state.sources.some((source) => dashboardKey(source.category) === dashboard);
}

function selectDashboardView(dashboard) {
  cancelScheduledSearchRender();
  if (dashboardKey(dashboard) !== dashboardKey(state.activeDashboard)) {
    resetMonitoringDateFilters();
  }
  const title = dashboardTitle(dashboard);
  if (!title) return;
  const isMfrNavigation = dashboardKey(dashboard) === "mfr";
  const isMfrPlaceholder = dashboardKey(dashboard) === "mfr dashboard";
  if (
    state.profile &&
    state.profile.role !== "master_admin" &&
    !state.sources.some((source) =>
      dashboardKey(source.category) === dashboardKey(dashboard)
    )
  ) return;

  if (!isMfrNavigation) state.mfrLoadToken += 1;
  if (!isMfrPlaceholder) state.mfrWeeklyLoadToken += 1;
  if (dashboard !== state.activeDashboard) {
    state.dataLoadId += 1;
    finishTableProgress(false);
  }
  state.activeDashboard = dashboard;
  updateDashboardView(dashboard);
  if (isMfrNavigation) {
    state.activeCategory = "";
    state.spreadsheetId = "";
    state.sheetName = "";
    renderSourceOptions();
    setSelectPlaceholder(els.sheetSelect, "Select a dashboard");
    clearTableData();
    loadMfrAttendanceData();
    return;
  }
  if (isMfrPlaceholder) {
    state.activeCategory = "";
    state.spreadsheetId = "";
    state.sheetName = "";
    renderSourceOptions();
    setSelectPlaceholder(els.sheetSelect, "Select a dashboard");
    clearTableData();
    loadMfrWeeklyDashboard();
    return;
  }
  if (!isDataDashboard(dashboard)) return;

  const dashboardSources = state.sources.filter((item) =>
    dashboardKey(item.category) === dashboard
  );
  if (!dashboardSources.length) {
    state.activeCategory = "";
    state.spreadsheetId = "";
    state.sheetName = "";
    renderSourceOptions();
    setSelectPlaceholder(els.sheetSelect, "No dashboard assigned");
    clearTableData();
    showEmptyState(
      `${title} dashboard not assigned`,
      `Ask your master administrator to assign the ${title} dashboard to your account.`,
    );
    return;
  }
  const activeSource = getActiveSource();
  const requestedSilSource = dashboard === "sil"
    ? dashboardSources.find((item) =>
      normalizeHeader(item.spreadsheetName) === normalizeHeader(SIL_SPREADSHEET_NAME)
    )
    : null;
  if (dashboard === "sil" && !requestedSilSource) {
    state.activeCategory = "";
    state.spreadsheetId = "";
    state.sheetName = "";
    renderSourceOptions();
    setSelectPlaceholder(els.sheetSelect, "SIL source not assigned");
    clearTableData();
    showEmptyState(
      "SIL source not assigned",
      `Ask your master administrator to assign "${SIL_SPREADSHEET_NAME}" to the SIL dashboard.`,
    );
    return;
  }
  const source = requestedSilSource || (activeSource &&
      dashboardKey(activeSource.category) === dashboard
    ? activeSource
    : dashboardSources[0]);
  const shouldReloadSilSheet = dashboard === "sil" &&
    normalizeHeader(state.sheetName) !== normalizeHeader(SIL_SHEET_NAME);
  if (source !== activeSource || shouldReloadSilSheet) {
    selectSource(sourceOptionValue(source));
  } else renderSourceOptions();
}

function updateDashboardView(dashboard) {
  if (state.manningSectionSummaryOpen) {
    state.manningSectionSummaryOpen = false;
    state.manningSummaryLoadToken += 1;
    document.body.classList.remove("manning-summary-open");
    els.manningSectionSummaryPage.classList.add("hidden");
  }
  const showsData = isDataDashboard(dashboard);
  const title = state.tardinessArchiveMode
    ? state.tardinessArchiveName
    : dashboardTitle(dashboard);
  const isMfr = dashboardKey(dashboard) === "mfr";
  const isMfrWeekly = dashboardKey(dashboard) === "mfr dashboard";
  els.dashboardTitle.textContent = title;
  const isAttendance = dashboard === "attendance";
  const isAbsentDashboard = dashboardKey(dashboard) === "dashboard 3";
  const isMomDashboard = dashboardKey(dashboard) === "dashboard 1";
  const isMonitoringDashboard = ["dashboard 2", "dashboard 3"].includes(
    dashboardKey(dashboard),
  );
  const canShowTardinessActions = dashboardKey(dashboard) === "dashboard 2";
  const canShowAbsentArchiveActions = dashboardKey(dashboard) === "dashboard 3";
  if (isAttendance) {
    els.attendanceSummaryButton.parentElement.appendChild(
      els.attendanceBackupButton,
    );
    els.attendanceSummaryButton.parentElement.appendChild(
      els.attendanceViewArchivesButton,
    );
    els.attendanceSummaryButton.parentElement.appendChild(
      els.attendanceYearEndBackupNotice,
    );
    els.attendanceSummaryButton.parentElement.appendChild(
      els.attendanceArchiveExitButton,
    );
  } else {
    els.attendanceBackupButton.remove();
    els.attendanceViewArchivesButton.remove();
    els.attendanceYearEndBackupNotice.remove();
    els.attendanceArchiveExitButton.remove();
  }
  const monitoringActionButtons = [
    [els.tardinessUploadButton, canShowTardinessActions],
    [els.tardinessBackupButton, canShowTardinessActions || canShowAbsentArchiveActions],
    [els.tardinessViewArchivesButton, canShowTardinessActions || canShowAbsentArchiveActions],
    [els.tardinessAddEntryButton, canShowTardinessActions],
  ];
  monitoringActionButtons.forEach(([button, canShow]) => {
    if (Boolean(canShow)) {
      els.tardinessSummaryAction.appendChild(button);
    } else {
      button.remove();
    }
  });
  if (!isMomDashboard) els.momCurrentMeetingSection.classList.add("hidden");
  els.momWeekFilterLabel.classList.toggle("hidden", !isMomDashboard);
  els.monitoringWeekFilterLabel.classList.toggle(
    "hidden",
    !isMonitoringDashboard || isAbsentDashboard,
  );
  els.monitoringDateFilterLabel.classList.toggle(
    "hidden",
    !isMonitoringDashboard || isAbsentDashboard,
  );
  els.absentAttendanceFromDateLabel.classList.toggle(
    "hidden",
    !isAbsentDashboard,
  );
  els.absentAttendanceToDateLabel.classList.toggle(
    "hidden",
    !isAbsentDashboard,
  );
  if (!isAbsentDashboard) {
    els.absentAttendanceNotice.classList.add("hidden");
  }
  els.attendanceFromDateLabel.classList.toggle("hidden", !isAttendance);
  els.attendanceToDateLabel.classList.toggle("hidden", !isAttendance);
  updateReportsDateFilterVisibility();
  updateMemberReportVisibility();
  updateDashboardStats();
  els.manningDashboardView.classList.toggle("hidden", !showsData);
  els.mfrDashboardView.classList.toggle("hidden", !isMfr);
  els.mfrWeeklyDashboardView.classList.toggle("hidden", !isMfrWeekly);
  els.comingSoonView.classList.toggle(
    "hidden",
    showsData || isMfr || isMfrWeekly,
  );
  els.comingSoonTitle.textContent = title;
  document.querySelectorAll("[data-dashboard]").forEach((item) => {
    const isActive = item.dataset.dashboard === dashboard;
    item.classList.toggle("active", isActive);
    if (isActive) item.setAttribute("aria-current", "page");
    else item.removeAttribute("aria-current");
  });
}

function updateCrudControls() {
  const canEdit = !state.tardinessArchiveMode && canEditManningRows();
  const canAddMasterlist = isMasterlistTemplateSheet();
  const canAddIdr = isIdrSheet();
  const isLeaveMonitoring = isLeaveMonitoringSheet();
  const isManningTable = isManningSheet();
  const canShowManningSectionSummary = state.activeDashboard === "manning";
  const isMom = dashboardKey(state.activeDashboard) === "dashboard 1";
  const hasMomColumns = isMom && getMomEditableColumnIndexes();
  const canAddRow = canEdit || canAddMasterlist || canAddIdr;
  const usesSummaryToolbar = canAddMasterlist || isManningTable || canAddIdr ||
    isLeaveMonitoring;
  els.tableToolbar.classList.toggle(
    "summary-toolbar-layout",
    usesSummaryToolbar,
  );
  els.tableToolbarActions.classList.toggle(
    "single-summary-toolbar-action",
    isManningTable,
  );
  if (usesSummaryToolbar) {
    els.summaryToolbarLeft.appendChild(els.statsGrid);
  } else if (els.statsGrid.parentElement === els.summaryToolbarLeft) {
    els.statsGridAnchor.parentElement.insertBefore(
      els.statsGrid,
      els.statsGridAnchor.nextSibling,
    );
  }
  els.tableAddButton.classList.toggle("hidden", !canAddRow);
  els.tableAddButton.textContent = isLeaveMonitoringSheet()
    ? "ADD LEAVE ENTRY"
    : canAddMasterlist || canAddIdr
    ? "ADD NEW ENTRY"
    : "+ Add row";
  els.tableAddButton.disabled = !canAddRow || !state.headers.length || state.openingRow;
  const selectedLeaveCount = state.selectedLeaveRows.size;
  els.bulkDeleteLeaveButton.classList.toggle(
    "hidden",
    !isLeaveMonitoring || !canEdit || selectedLeaveCount === 0,
  );
  els.bulkDeleteLeaveButton.textContent =
    `DELETE SELECTED (${selectedLeaveCount})`;
  els.bulkDeleteLeaveButton.disabled =
    !isLeaveMonitoring || !canEdit || !selectedLeaveCount ||
    state.deletingRow || state.savingRow || state.isRefreshing;
  els.idrSummaryButton.classList.toggle("hidden", !canAddIdr);
  els.idrQualifyButton.classList.toggle("hidden", !canAddIdr);
  els.idrQualifyManualButton.classList.toggle("hidden", !canAddIdr);
  const canTardinessActions =
    dashboardKey(state.activeDashboard) === "dashboard 2";
  const canMonitoringArchiveActions = canTardinessActions ||
    isAbsentMonitoringDashboard();
  const canShowAttendanceBackup = isAttendanceDashboard() &&
    state.profile?.role === "master_admin" && !state.tardinessArchiveMode;
  els.attendanceBackupButton.classList.toggle(
    "hidden",
    !canShowAttendanceBackup,
  );
  els.attendanceBackupButton.disabled =
    !canShowAttendanceBackup || !state.headers.length ||
    !getAttendanceDateColumns().length ||
    state.savingTardinessBackup || state.isRefreshing ||
    state.savingTardinessRow || state.savingRow ||
    state.attendanceCellSaveCount > 0;
  const canShowAttendanceArchives = isAttendanceDashboard() &&
    state.profile?.role === "master_admin" && !state.tardinessArchiveMode;
  els.attendanceViewArchivesButton.classList.toggle(
    "hidden",
    !canShowAttendanceArchives,
  );
  els.attendanceViewArchivesButton.disabled =
    !canShowAttendanceArchives || state.loadingTardinessArchives ||
    state.savingTardinessBackup;
  els.attendanceYearEndBackupNotice.classList.toggle(
    "hidden",
    !canShowAttendanceArchives,
  );
  els.attendanceArchiveExitButton.classList.toggle(
    "hidden",
    !isAttendanceDashboard() || !state.tardinessArchiveMode,
  );
  els.attendanceArchiveExitButton.disabled = state.loadingTardinessArchives;
  const isTardinessArchiveView = state.tardinessArchiveMode;
  els.tardinessUploadButton.classList.toggle(
    "hidden",
    !canTardinessActions || isTardinessArchiveView,
  );
  els.tardinessUploadButton.disabled =
    !canTardinessActions || isTardinessArchiveView || !state.headers.length ||
    state.readingTardinessUpload || state.validatingTardinessUpload ||
    state.savingTardinessUpload;
  const canBackupTardiness = canMonitoringArchiveActions &&
    state.profile?.role === "master_admin" && !isTardinessArchiveView;
  els.tardinessBackupButton.textContent = isAbsentMonitoringDashboard()
    ? "BACKUP ABSENCES"
    : "BACKUP & CLEAR";
  els.tardinessBackupButton.classList.toggle("hidden", !canBackupTardiness);
  els.tardinessBackupButton.disabled =
    !canBackupTardiness ||
    (isAbsentMonitoringDashboard()
      ? !getAbsentAttendanceArchiveRows().length
      : !state.rows.length) ||
    state.savingTardinessBackup || state.loadingTardinessArchives ||
    state.savingTardinessUpload || state.savingTardinessEntry ||
    state.savingTardinessRow || state.savingAbsentDetails ||
    state.attendanceCellSaveCount > 0 ||
    state.isRefreshing;
  els.tardinessViewArchivesButton.classList.toggle(
    "hidden",
    !canBackupTardiness,
  );
  els.tardinessViewArchivesButton.disabled =
    !canBackupTardiness || state.loadingTardinessArchives ||
    state.savingTardinessBackup;
  els.tardinessAddEntryButton.classList.toggle(
    "hidden",
    !canTardinessActions || isTardinessArchiveView,
  );
  els.tardinessAddEntryButton.disabled =
    !canTardinessActions || isTardinessArchiveView || !state.headers.length ||
    state.savingTardinessEntry;
  els.tardinessArchiveExitButton.classList.toggle(
    "hidden",
    !isTardinessArchiveView,
  );
  els.mikaUploadButton.classList.toggle("hidden", !canAddMasterlist);
  els.mikaUploadButton.disabled =
    !canAddMasterlist || !state.headers.length || state.readingMikaUpload ||
    state.savingMikaUpload;
  els.masterlistSummaryButton.classList.toggle("hidden", !canAddMasterlist);
  els.masterlistSummaryButton.disabled = !canAddMasterlist || !state.headers.length;
  els.masterlistAttritionButton.classList.toggle("hidden", !canAddMasterlist);
  els.masterlistAttritionButton.disabled = !canAddMasterlist || !state.headers.length;
  els.leaveSummaryButton.classList.toggle("hidden", !isLeaveMonitoring);
  els.leaveSummaryButton.disabled = !isLeaveMonitoring || !state.headers.length;
  els.manningSectionSummaryTopButton.classList.toggle(
    "hidden",
    !canShowManningSectionSummary,
  );
  els.manningSectionSummaryTopButton.disabled = !canShowManningSectionSummary;
  els.readOnlyNotice.classList.toggle(
    "hidden",
    canAddRow || isAttendanceDashboard() || isMom ||
      isTardinessSummaryDashboard(),
  );
  els.momCurrentMeetingSection.classList.toggle(
    "hidden",
    !isMom || !hasMomColumns,
  );
  els.momAddRowButton.disabled = !isMom || !getMomEditableColumnIndexes() ||
    state.savingMomRows || state.savingMomCells > 0 ||
    state.momDraftRows.length >= 100;
  updateMomSaveButton();
}

function renderSourceOptions() {
  els.sourceSelect.innerHTML = "";
  const sources = state.sources.filter((source) =>
    dashboardKey(source.category) === state.activeDashboard
  );
  if (!sources.length) {
    setSelectPlaceholder(els.sourceSelect, "No spreadsheets assigned");
    updateRefreshButton();
    return;
  }

  const nameCounts = new Map();
  sources.forEach((source) => {
    const name = source.spreadsheetName || source.spreadsheetId;
    nameCounts.set(name, (nameCounts.get(name) || 0) + 1);
  });
  sources.forEach((source) => {
    const option = document.createElement("option");
    option.value = sourceOptionValue(source);
    const name = source.spreadsheetName || source.spreadsheetId;
    option.textContent = nameCounts.get(name) > 1
      ? `${name} (${source.spreadsheetId.slice(-6)})`
      : name;
    els.sourceSelect.appendChild(option);
  });
  els.sourceSelect.disabled = false;
  const activeSource = getActiveSource();
  els.sourceSelect.value = activeSource
    ? sourceOptionValue(activeSource)
    : sourceOptionValue(sources[0]);
  updateRefreshButton();
}

async function loadAssignedDashboard() {
  const { data, error } = await window.madamSupabase
    .from("user_dashboards")
    .select("category, spreadsheet_id, spreadsheet_name, sheet_name, allowed_sheets, created_at")
    .eq("user_id", state.user.id)
    .order("category")
    .order("created_at")
    .order("spreadsheet_name");
  if (error) throw error;
  if (!data?.length) {
    state.sources = [];
    updateDashboardNavigationAccess();
    if (state.profile?.role !== "master_admin") {
      state.activeDashboard = "manning";
      state.activeCategory = "";
      state.spreadsheetId = "";
      state.sheetName = "";
      state.dataLoadId += 1;
      state.mfrLoadToken += 1;
      state.mfrWeeklyLoadToken += 1;
      updateDashboardView("manning");
      clearTableData();
      els.dashboardNav.querySelectorAll("button[data-dashboard]").forEach(
        (button) => {
          button.classList.remove("active");
          button.removeAttribute("aria-current");
        },
      );
      els.dashboardTitle.textContent = "No dashboard assigned";
    }
    els.connectionLabel.textContent = "No dashboard assigned";
    setSelectPlaceholder(els.sourceSelect, "No dashboard assigned");
    setSelectPlaceholder(els.sheetSelect, "No dashboard assigned");
    showEmptyState("No dashboard assigned", "Ask your master administrator to assign a dashboard to your account.");
    updateRefreshButton();
    return;
  }

  state.sources = data.map((source) => ({
    category: source.category,
    spreadsheetId: source.spreadsheet_id,
    spreadsheetName: source.spreadsheet_name || source.spreadsheet_id,
    sheetName: source.sheet_name,
    allowedSheets: Array.isArray(source.allowed_sheets) && source.allowed_sheets.length
      ? source.allowed_sheets
      : [source.sheet_name]
  }));
  const visibleDashboardButtons = updateDashboardNavigationAccess();
  const initialDashboard = state.profile.role === "master_admin"
    ? state.activeDashboard
    : visibleDashboardButtons.find((button) =>
        !["mfr", "mfr dashboard"].includes(
          dashboardKey(button.dataset.dashboard),
        )
      )?.dataset.dashboard ||
      visibleDashboardButtons[0]?.dataset.dashboard ||
      dashboardKey(state.sources[0]?.category);
  selectDashboardView(initialDashboard);
}

async function selectSource(sourceKey) {
  cancelScheduledSearchRender();
  const source = state.sources.find((item) =>
    sourceOptionValue(item) === sourceKey
  );
  if (!source) return;
  const dataLoadId = ++state.dataLoadId;
  const dashboard = dashboardKey(source.category);
  state.tardinessArchiveMode = false;
  state.tardinessArchiveName = "";
  resetMonitoringDateFilters();
  state.activeDashboard = dashboard;
  updateDashboardView(dashboard);
  state.activeCategory = source.category;
  state.spreadsheetId = source.spreadsheetId;
  state.sheetName = source.sheetName || "";
  renderSourceOptions();
  updateCrudControls();
  startTableProgress();
  const loaded = dashboardKey(dashboard) === "dashboard 3"
    ? await loadAbsentAttendanceData(dataLoadId)
    : await loadSpreadsheet(state.spreadsheetId, dataLoadId);
  if (dataLoadId === state.dataLoadId) finishTableProgress(loaded);
}

function updateAbsentAttendanceDateBounds(previousFrom = "", previousTo = "") {
  const dates = state.absentAttendanceDates;
  const fromInput = els.absentAttendanceFromDate;
  const toInput = els.absentAttendanceToDate;
  if (!dates.length) {
    for (const input of [fromInput, toInput]) {
      input.value = "";
      input.min = "";
      input.max = "";
      input.disabled = true;
      syncFormattedDatePicker(input);
    }
    return;
  }
  const firstDate = dates[0];
  const lastDate = dates[dates.length - 1];
  for (const input of [fromInput, toInput]) {
    input.min = firstDate;
    input.max = lastDate;
    input.disabled = false;
  }
  const inRange = (value) => value && value >= firstDate && value <= lastDate;
  fromInput.value = inRange(previousFrom) ? previousFrom : firstDate;
  toInput.value = inRange(previousTo) ? previousTo : lastDate;
  if (fromInput.value > toInput.value) {
    fromInput.value = firstDate;
    toInput.value = lastDate;
  }
  syncFormattedDatePicker(fromInput);
  syncFormattedDatePicker(toInput);
}

function updateAbsentAttendanceNotice() {
  if (!isAbsentMonitoringDashboard()) {
    els.absentAttendanceNotice.classList.add("hidden");
    return;
  }
  const fromDate = els.absentAttendanceFromDate.value;
  const toDate = els.absentAttendanceToDate.value;
  let message = "";
  if (fromDate && toDate && fromDate > toDate) {
    message = "The From date must be on or before the To date.";
  } else if (!state.absentAttendanceSheetCount) {
    message = state.absentAttendanceLoadErrors[0] ||
      "No assigned Attendance sheets were found.";
  } else if (state.absentAttendanceLoadErrors.length) {
    const errors = state.absentAttendanceLoadErrors.slice(0, 3).join(" ");
    const remaining = state.absentAttendanceLoadErrors.length - 3;
    message =
      `Loaded ${state.absentAttendanceSheetCount} Attendance sheets; ${state.absentAttendanceLoadErrors.length} failed. ${errors}${
        remaining > 0 ? ` ${remaining} additional sheet errors.` : ""
      }`;
  } else if (!filteredRows().length) {
    message = "No A.STAT = AB records match the selected date range.";
  }
  if (state.absentDetailsLoadError) {
    message = [message, state.absentDetailsLoadError].filter(Boolean).join(" ");
  }
  if (state.absentAttendanceSyncError) {
    message = [message, state.absentAttendanceSyncError].filter(Boolean).join(" ");
  }
  els.absentAttendanceNotice.textContent = message;
  els.absentAttendanceNotice.classList.toggle("hidden", !message);
}

function updateAbsentDetailsAvailability() {
  state.absentDetailsLoaded = state.absentDropdownOptionsLoaded &&
    state.absentSpreadsheetDetailsLoaded;
  const unavailable = [];
  if (!state.absentDropdownOptionsLoaded) unavailable.push("dropdown choices");
  if (!state.absentSpreadsheetDetailsLoaded) {
    unavailable.push("spreadsheet details");
  }
  state.absentDetailsLoadError = state.absentDetailsLoaded
    ? ""
    : `Loading or unable to load ${unavailable.join(" and ")}. Editing is disabled until both are available.`;
}

function getAbsentAttendanceArchiveRows() {
  const dateIndex = state.headers.findIndex((header) =>
    normalizeHeader(header) === "date"
  );
  if (dateIndex < 0) return [];
  const fromDate = els.absentAttendanceFromDate.value;
  const toDate = els.absentAttendanceToDate.value;
  if (fromDate && toDate && fromDate > toDate) return [];
  return state.rows.filter((row) => {
    const date = String(row[dateIndex] ?? "").trim();
    return date && (!fromDate || date >= fromDate) &&
      (!toDate || date <= toDate);
  });
}

async function buildAbsentAttendanceSnapshot(requests, shouldCancel = () => false) {
  const loadedSheets = [];
  const loadErrors = [];
  const absentRowsByKey = new Map();
  const availableDates = new Set();
  const groupedRequests = new Map();
  requests.forEach((request) => {
    const key = JSON.stringify([
      request.source.category,
      request.source.spreadsheetId,
    ]);
    const group = groupedRequests.get(key) || {
      source: request.source,
      requests: [],
    };
    group.requests.push(request);
    groupedRequests.set(key, group);
  });
  const sheetChunkSize = 8;
  const sourceGroups = [...groupedRequests.values()].flatMap((group) => {
    const chunks = [];
    for (
      let startIndex = 0;
      startIndex < group.requests.length;
      startIndex += sheetChunkSize
    ) {
      chunks.push({
        source: group.source,
        requests: group.requests.slice(
          startIndex,
          startIndex + sheetChunkSize,
        ),
      });
    }
    return chunks;
  });
  const batchSize = 4;
  for (let startIndex = 0; startIndex < sourceGroups.length; startIndex += batchSize) {
    const batch = sourceGroups.slice(startIndex, startIndex + batchSize);
    const batchResults = await Promise.all(batch.map(async (request) => {
      try {
        const payload = await api("attendanceValuesBatch", {
          category: request.source.category,
          spreadsheetId: request.source.spreadsheetId,
          sheetNames: request.requests.map((item) => item.sheetName),
        });
        return request.requests.map((sheetRequest) => {
          const sheetPayload = payload.sheets?.[sheetRequest.sheetName];
          if (!sheetPayload) {
            return {
              request: sheetRequest,
              error: `No data was returned for "${sheetRequest.sheetName}".`,
            };
          }
          const previousAttendanceFrom = els.attendanceFromDate.value;
          const previousAttendanceTo = els.attendanceToDate.value;
          try {
            els.attendanceFromDate.value = "";
            els.attendanceToDate.value = "";
            return {
              request: sheetRequest,
              data: parseMfrAttendanceSheet(
                sheetRequest.source,
                sheetRequest.sheetName,
                sheetPayload,
              ),
            };
          } catch (error) {
            return {
              request: sheetRequest,
              error: error instanceof Error ? error.message : String(error),
            };
          } finally {
            els.attendanceFromDate.value = previousAttendanceFrom;
            els.attendanceToDate.value = previousAttendanceTo;
          }
        });
      } catch (error) {
        const message = error instanceof Error ? error.message : String(error);
        return request.requests.map((sheetRequest) => ({
          request: sheetRequest,
          error: message,
        }));
      }
    }));
    if (shouldCancel()) return null;
    batchResults.flat().forEach((result) => {
      if (result.error) {
        const sourceName = result.request.source.spreadsheetName ||
          result.request.source.spreadsheetId;
        const message = `${sourceName} / ${result.request.sheetName}: ${result.error}`;
        loadErrors.push(message);
        console.error(
          "Could not load an Attendance sheet for Absent Monitoring:",
          message,
        );
        return;
      }
      loadedSheets.push(result);
      result.data.dates.forEach((date) => availableDates.add(date));
      result.data.rows.forEach((employee) => {
        employee.byDate.forEach((attendance, date) => {
          if (normalizeMfrStatus(attendance.status) !== "AB") return;
          const empCode = String(employee.empCode ?? "").trim();
          const name = String(employee.name ?? "").trim();
          const identity = empCode
            ? `CODE:${empCode.toUpperCase()}`
            : `NAME:${normalizeHeader(name)}`;
          if (!identity || identity === "NAME:") return;
          const key = `${date}|${identity}`;
          const section = String(attendance.area || employee.area || "").trim();
          let record = absentRowsByKey.get(key);
          if (!record) {
            record = {
              date,
              empCode,
              name,
              section,
              position: String(employee.position ?? "").trim(),
            };
            absentRowsByKey.set(key, record);
          } else {
            if (!record.empCode) record.empCode = empCode;
            if (!record.name) record.name = name;
            if (attendance.area || !record.section) record.section = section;
            if (!record.position) {
              record.position = String(employee.position ?? "").trim();
            }
          }
        });
      });
    });
  }
  if (shouldCancel()) return null;

  const occurrenceCounts = new Map();
  const rows = [...absentRowsByKey.values()]
    .sort((first, second) =>
      first.date.localeCompare(second.date) ||
      first.name.localeCompare(second.name) ||
      first.empCode.localeCompare(second.empCode)
    )
    .map((record) => {
      const date = parseDashboardDate(record.date);
      const month = date
        ? DASHBOARD_MONTH_NAMES[date.getUTCMonth()].toUpperCase()
        : "";
      const week = date ? String(getMfrIsoWeekNumber(date)) : "";
      const employeeKey = record.empCode.trim().toUpperCase() ||
        normalizeHeader(record.name);
      const occurrenceKey = `${employeeKey}|${record.date.slice(0, 7)}`;
      const occurrence = (occurrenceCounts.get(occurrenceKey) || 0) + 1;
      occurrenceCounts.set(occurrenceKey, occurrence);
      return [
        month,
        week,
        record.date,
        record.empCode,
        record.name,
        record.section,
        record.position,
        String(occurrence),
      ];
    });
  return {
    rows,
    dates: [...availableDates].sort(),
    loadedSheets,
    loadErrors,
  };
}

function getAbsentMonitoringSource() {
  return state.sources.find((source) =>
    normalizeHeader(source.category) === "dashboard3"
  );
}

async function syncAbsentMonitoringRows(rows) {
  const source = getAbsentMonitoringSource();
  if (!source) {
    throw new Error("The ABSENT MONITORING dashboard is not assigned to this account.");
  }
  if (rows.some((row) => !String(row[3] ?? "").trim())) {
    throw new Error(
      "At least one absent record has no EMPCODE; the spreadsheet was left unchanged to avoid losing saved details.",
    );
  }
  return await api("absentMonitoringSync", {
    category: source.category,
    spreadsheetId: source.spreadsheetId,
    rows,
  });
}

let absentMonitoringSyncQueue = Promise.resolve();
let absentAttendanceSyncTimer = null;
let absentAttendanceSyncGeneration = 0;
let absentAttendanceSyncLastStartedAt = 0;
const ABSENT_ATTENDANCE_SYNC_DEBOUNCE_MS = 10_000;
const ABSENT_ATTENDANCE_SYNC_MIN_INTERVAL_MS = 60_000;

function queueAbsentMonitoringSync(rows, shouldRun = () => true) {
  const pending = absentMonitoringSyncQueue.then(() => {
    if (!shouldRun()) return null;
    return syncAbsentMonitoringRows(rows);
  });
  absentMonitoringSyncQueue = pending.then(
    () => undefined,
    () => undefined,
  );
  return pending;
}

function scheduleAbsentMonitoringSync() {
  const generation = ++absentAttendanceSyncGeneration;
  if (absentAttendanceSyncTimer !== null) {
    window.clearTimeout(absentAttendanceSyncTimer);
  }
  const quietPeriod = ABSENT_ATTENDANCE_SYNC_DEBOUNCE_MS;
  const rateLimitDelay = absentAttendanceSyncLastStartedAt +
    ABSENT_ATTENDANCE_SYNC_MIN_INTERVAL_MS - Date.now();
  absentAttendanceSyncTimer = window.setTimeout(() => {
    absentAttendanceSyncTimer = null;
    absentAttendanceSyncLastStartedAt = Date.now();
    void syncAbsentMonitoringAfterAttendanceEdits(generation);
  }, Math.max(quietPeriod, rateLimitDelay));
}

async function syncAbsentMonitoringAfterAttendanceEdits(generation) {
  if (generation !== absentAttendanceSyncGeneration) return;
  if (state.attendanceCellSaveCount > 0) {
    absentAttendanceSyncTimer = window.setTimeout(() => {
      absentAttendanceSyncTimer = null;
      void syncAbsentMonitoringAfterAttendanceEdits(generation);
    }, 250);
    return;
  }

  try {
    const requests = getMfrAttendanceRequests();
    if (!requests.length) {
      throw new Error("No assigned Attendance sheets were found.");
    }
    const snapshot = await buildAbsentAttendanceSnapshot(
      requests,
      () => generation !== absentAttendanceSyncGeneration,
    );
    if (!snapshot || generation !== absentAttendanceSyncGeneration) return;
    if (snapshot.loadErrors.length) {
      throw new Error(
        `One or more assigned Attendance sheets could not be loaded; the Absent Monitoring spreadsheet was left unchanged. ${
          snapshot.loadErrors.slice(0, 3).join(" ")
        }`,
      );
    }
    await queueAbsentMonitoringSync(
      snapshot.rows,
      () => generation === absentAttendanceSyncGeneration,
    );
    if (generation === absentAttendanceSyncGeneration) {
      state.absentAttendanceSyncError = "";
      if (isAbsentMonitoringDashboard()) updateAbsentAttendanceNotice();
    }
  } catch (syncError) {
    if (generation !== absentAttendanceSyncGeneration) return;
    const message = syncError instanceof Error
      ? syncError.message
      : String(syncError);
    console.error("Attendance was saved, but Absent Monitoring sync failed:", syncError);
    state.absentAttendanceSyncError =
      `Attendance was saved, but Absent Monitoring sync failed: ${message}`;
    if (isAbsentMonitoringDashboard()) updateAbsentAttendanceNotice();
  }
}

async function loadAbsentAttendanceData(dataLoadId = state.dataLoadId) {
  const previousFrom = els.absentAttendanceFromDate.value;
  const previousTo = els.absentAttendanceToDate.value;
  const requests = getMfrAttendanceRequests();
  state.absentAttendanceLoading = true;
  state.sheets = [];
  setSelectPlaceholder(els.sheetSelect, "All assigned Attendance sheets");
  state.absentAttendanceDates = [];
  state.absentAttendanceLoadErrors = [];
  state.absentAttendanceSyncError = "";
  state.absentAttendanceSheetCount = 0;
  state.absentDetailsByKey = new Map();
  state.absentDetailsLoaded = false;
  state.absentDropdownOptionsLoaded = false;
  state.absentSpreadsheetDetailsLoaded = false;
  state.absentDetailsLoadError = "";
  state.absentDetailsRowIndex = null;
  state.absentEditRowIndex = null;
  state.headers = [...ABSENT_ATTENDANCE_HEADERS];
  state.headerRowNumber = 1;
  state.rows = [];
  state.rowNumbers = [];
  state.displayRows = [state.headers];
  state.rawRows = [state.headers];
  state.rowIndexByReference = new Map();
  state.dashboardDropdownOptions = {};
  state.dashboardHiddenDropdownOptions = {};
  els.absentAttendanceNotice.textContent = requests.length
    ? `Loading A.STAT = AB from ${requests.length} assigned Attendance sheet(s)...`
    : "No assigned Attendance sheets were found.";
  els.absentAttendanceNotice.classList.remove("hidden");
  updateAbsentAttendanceDateBounds(previousFrom, previousTo);
  updateCrudControls();
  if (!requests.length) {
    state.absentAttendanceLoadErrors = [
      "No assigned Attendance sheets were found.",
    ];
    state.absentAttendanceLoading = false;
    updateSectionFilterOptions();
    updateDashboardStats();
    renderTable();
    updateAbsentAttendanceNotice();
    return false;
  }

  try {
    updateAbsentDetailsAvailability();
    api("dropdownOptions").then((dropdownData) => {
      if (dataLoadId !== state.dataLoadId || !isAbsentMonitoringDashboard()) {
        return;
      }
      state.dashboardDropdownOptions = dropdownData.options || {};
      state.dashboardHiddenDropdownOptions = dropdownData.hiddenOptions || {};
      state.absentDropdownOptionsLoaded = true;
      updateAbsentDetailsAvailability();
      if (!state.absentAttendanceLoading) {
        updateAbsentAttendanceNotice();
        updateCrudControls();
      }
    }).catch((error) => {
      if (dataLoadId !== state.dataLoadId || !isAbsentMonitoringDashboard()) {
        return;
      }
      state.absentDropdownOptionsLoaded = false;
      updateAbsentDetailsAvailability();
      console.error("Could not load Absent Monitoring dropdown choices:", error);
      if (!state.absentAttendanceLoading) {
        updateAbsentAttendanceNotice();
        updateCrudControls();
      }
    });

    const snapshot = await buildAbsentAttendanceSnapshot(
      requests,
      () => dataLoadId !== state.dataLoadId || !isAbsentMonitoringDashboard(),
    );
    if (!snapshot) return false;
    const { rows, dates, loadedSheets, loadErrors } = snapshot;
    state.absentAttendanceDates = dates;
    state.absentAttendanceSheetCount = loadedSheets.length;
    state.absentAttendanceLoadErrors = loadErrors;
    const headers = [...ABSENT_ATTENDANCE_HEADERS];
    state.headers = headers;
    state.headerRowNumber = 1;
    state.rows = rows;
    state.rowNumbers = rows.map((_, index) => index + 2);
    state.displayRows = [headers, ...rows];
    state.rawRows = state.displayRows;
    state.rowIndexByReference = new Map(
      rows.map((row, index) => [row, index]),
    );
    if (loadErrors.length) {
      state.absentAttendanceSyncError =
        "The spreadsheet was not synchronized because one or more assigned Attendance sheets could not be loaded.";
      updateAbsentDetailsAvailability();
    } else {
      state.absentAttendanceSyncError = "";
      updateAbsentDetailsAvailability();
      void queueAbsentMonitoringSync(
        rows,
        () => dataLoadId === state.dataLoadId &&
          isAbsentMonitoringDashboard(),
      ).then((syncData) => {
        if (!syncData || dataLoadId !== state.dataLoadId ||
          !isAbsentMonitoringDashboard()) {
          return;
        }
        state.absentDetailsByKey = new Map(
          (Array.isArray(syncData.records) ? syncData.records : [])
            .flatMap((record) => {
              const employeeCode = String(record.employeeCode ?? "").trim();
              const date = String(record.date ?? "").trim();
              if (!employeeCode || !date) return [];
              return [[
                getAbsentDetailsKey(employeeCode, date),
                record.values && typeof record.values === "object" &&
                    !Array.isArray(record.values)
                  ? record.values
                  : {},
              ]];
            }),
        );
        state.absentSpreadsheetDetailsLoaded = true;
        updateAbsentDetailsAvailability();
        updateAbsentAttendanceNotice();
        updateCrudControls();
      }).catch((error) => {
        if (dataLoadId !== state.dataLoadId || !isAbsentMonitoringDashboard()) {
          return;
        }
        state.absentAttendanceSyncError =
          `Spreadsheet sync failed: ${error instanceof Error ? error.message : String(error)}`;
        state.absentSpreadsheetDetailsLoaded = false;
        updateAbsentDetailsAvailability();
        console.error("Could not sync Absent Monitoring spreadsheet:", error);
        updateAbsentAttendanceNotice();
        updateCrudControls();
      });
    }
    updateAbsentAttendanceDateBounds(previousFrom, previousTo);
    document.querySelector(".status-dot").classList.toggle(
      "online",
      loadedSheets.length > 0,
    );
    els.connectionLabel.textContent = loadedSheets.length
      ? `Connected: ${state.profile.username}`
      : "Attendance data unavailable";
    updateSectionFilterOptions();
    updateCrudControls();
    renderTable();
    updateAbsentAttendanceNotice();
    return loadedSheets.length > 0;
  } finally {
    if (dataLoadId === state.dataLoadId) {
      state.absentAttendanceLoading = false;
      updateCrudControls();
      updateRefreshButton();
    }
  }
}

async function refreshSpreadsheet() {
  cancelScheduledSearchRender();
  if (state.isRefreshing || state.savingMomRows || state.savingMomCells) return;
  const source = getActiveSource();
  if (!source) return;

  if (state.tardinessArchiveMode) {
    state.tardinessArchiveMode = false;
    state.tardinessArchiveName = "";
    els.dashboardTitle.textContent = dashboardTitle(state.activeDashboard);
    updateCrudControls();
  }
  const dataLoadId = ++state.dataLoadId;
  state.isRefreshing = true;
  els.refreshButton.disabled = true;
  els.refreshButtonLabel.textContent = "Refreshing...";
  startTableProgress();
  let refreshed = false;
  try {
    refreshed = isAbsentMonitoringDashboard()
      ? await loadAbsentAttendanceData(dataLoadId)
      : !state.sheetName || !state.sheets.some((sheet) => sheet.properties.title === state.sheetName)
      ? await loadSpreadsheet(state.spreadsheetId, dataLoadId)
      : await loadSheetData(dataLoadId);
  } finally {
    if (dataLoadId === state.dataLoadId) finishTableProgress(refreshed);
    state.isRefreshing = false;
    updateRefreshButton();
    applyPendingAppUpdate();
  }
}

const queuedDashboardEditActions = new Set([
  "update",
  "plantillaRowUpdate",
  "attendanceRelieverRowUpdate",
  "attendanceCellUpdate",
  "tardinessRowUpdate",
  "absentDetailsUpdate",
  "idrRowUpdate",
  "momCellUpdate",
  "leaveRowUpdate",
  "masterlistRegularize",
  "masterlistRowUpdate",
  "masterlistInactiveRowUpdate",
]);

async function invokeApi(action, payload = {}) {
  if (!window.madamSupabase) throw new Error("The authenticated connection is unavailable.");
  const { data, error } = await window.madamSupabase.functions.invoke("user-sheets", {
    body: {
      action,
      category: state.activeCategory,
      spreadsheetId: state.spreadsheetId,
      ...payload
    }
  });
  if (error) {
    if (error.context instanceof Response) {
      const responseBody = await error.context.clone().json().catch(() => null);
      if (typeof responseBody?.error === "string") throw new Error(responseBody.error);
    }
    throw new Error(error.message || "The spreadsheet request failed.");
  }
  if (data?.error) throw new Error(data.error);
  return data;
}

function waitForQueueDelay(milliseconds) {
  return new Promise((resolve) => window.setTimeout(resolve, milliseconds));
}

const queuedDashboardEditWaiters = new Map();
let queuedDashboardEditMonitorActive = false;
let dashboardEditQueueUnavailable = false;
let directDashboardEditQueue = Promise.resolve();
let directDashboardEditLastStartedAt = 0;

function waitForQueuedDashboardEdit(queueId, options = {}) {
  return new Promise((resolve, reject) => {
    queuedDashboardEditWaiters.set(queueId, {
      resolve,
      reject,
      onStatus: options.onStatus,
    });
    void monitorQueuedDashboardEdits();
  });
}

async function monitorQueuedDashboardEdits() {
  if (queuedDashboardEditMonitorActive) return;
  queuedDashboardEditMonitorActive = true;
  let delay = 1000;
  try {
    while (queuedDashboardEditWaiters.size) {
      const [queueId, waiter] = queuedDashboardEditWaiters.entries().next().value;
      let status;
      try {
        status = await invokeApi("dashboardEditQueueStatus", { queueId });
      } catch (error) {
        console.error("Could not check queued dashboard edit status:", error);
        await waitForQueueDelay(5000);
        continue;
      }
      if (typeof waiter.onStatus === "function") waiter.onStatus(status);
      if (status.status === "done") {
        queuedDashboardEditWaiters.delete(queueId);
        waiter.resolve(status.result);
        delay = 1000;
        continue;
      }
      if (status.status === "failed") {
        queuedDashboardEditWaiters.delete(queueId);
        waiter.reject(new Error(
          status.error || "The queued dashboard edit could not be saved.",
        ));
        delay = 1000;
        continue;
      }
      await waitForQueueDelay(delay);
      delay = Math.min(5000, delay + 500);
    }
  } finally {
    queuedDashboardEditMonitorActive = false;
    if (queuedDashboardEditWaiters.size) {
      void monitorQueuedDashboardEdits();
    }
  }
}

async function resumePendingDashboardEdits(queueIds) {
  let failedCount = 0;
  let lastError = "";
  for (const queueId of queueIds) {
    try {
      await waitForQueuedDashboardEdit(queueId);
    } catch (error) {
      failedCount += 1;
      lastError = error.message || String(error);
      console.error(`Queued dashboard edit ${queueId} failed:`, error);
    }
  }
  if (failedCount) {
    toast(`${failedCount} queued edit(s) could not be saved. ${lastError}`);
  }
}

function queueDirectDashboardEdit(action, payload, options) {
  const result = directDashboardEditQueue.then(async () => {
    const delay = Math.max(
      0,
      3000 - (Date.now() - directDashboardEditLastStartedAt),
    );
    if (delay) await waitForQueueDelay(delay);
    directDashboardEditLastStartedAt = Date.now();
    return await invokeApi(action, payload);
  });
  directDashboardEditQueue = result.then(
    () => undefined,
    () => undefined,
  );
  if (typeof options.onQueued === "function") {
    options.onQueued({ localQueue: true });
  }
  return result;
}

function isDashboardEditQuotaError(error) {
  const message = error?.message || String(error);
  return /(quota|rate.?limit|too many requests|\b429\b)/i.test(message);
}

async function api(action, payload = {}, options = {}) {
  if (!queuedDashboardEditActions.has(action)) {
    return await invokeApi(action, payload);
  }
  const category = payload.category ?? state.activeCategory;
  const spreadsheetId = payload.spreadsheetId ?? state.spreadsheetId;
  const directPayload = { ...payload, category, spreadsheetId };

  try {
    return await invokeApi(action, directPayload);
  } catch (error) {
    if (!isDashboardEditQuotaError(error)) throw error;
    if (dashboardEditQueueUnavailable) {
      return await queueDirectDashboardEdit(action, directPayload, options);
    }
  }

  let queueItem;
  try {
    queueItem = await invokeApi("dashboardEditEnqueue", {
      category,
      spreadsheetId,
      editAction: action,
      editPayload: payload,
    });
  } catch (error) {
    if (error.message !== "Unsupported spreadsheet action.") throw error;
    if (!dashboardEditQueueUnavailable) {
      dashboardEditQueueUnavailable = true;
      console.warn(
        "The spreadsheet service does not support queued edits; saving directly.",
      );
    }
    return await queueDirectDashboardEdit(action, directPayload, options);
  }
  if (typeof options.onQueued === "function") {
    options.onQueued(queueItem);
  }
  return await waitForQueuedDashboardEdit(queueItem.queueId, options);
}

async function loadSpreadsheet(id, dataLoadId = ++state.dataLoadId) {
  if (!id) return false;
  state.spreadsheetId = id;
  setSelectPlaceholder(els.sheetSelect, "Loading sheets...");
  clearTableData();
  try {
    const activeSource = getActiveSource();
    const metadataCacheKey = JSON.stringify([
      normalizeHeader(activeSource?.category),
      id,
      [...(activeSource?.allowedSheets || [])].sort(),
    ]);
    const now = Date.now();
    for (const [key, entry] of state.spreadsheetMetadataCache) {
      if (!entry.pending && entry.expiresAt <= now) {
        state.spreadsheetMetadataCache.delete(key);
      }
    }
    let data;
    const cached = state.spreadsheetMetadataCache.get(metadataCacheKey);
    if (cached?.data && cached.expiresAt > now) {
      data = cached.data;
    } else if (cached?.pending) {
      data = await cached.pending;
    } else {
      const pending = api("metadata");
      state.spreadsheetMetadataCache.set(metadataCacheKey, {
        expiresAt: 0,
        pending,
      });
      try {
        data = await pending;
        state.spreadsheetMetadataCache.set(metadataCacheKey, {
          expiresAt: Date.now() + 30_000,
          data,
        });
      } catch (error) {
        state.spreadsheetMetadataCache.delete(metadataCacheKey);
        throw error;
      }
    }
    if (dataLoadId !== state.dataLoadId) return false;
    const allowedSheets = new Set(activeSource?.allowedSheets || []);
    state.sheets = (data.sheets || []).filter((sheet) =>
      allowedSheets.has(sheet.properties?.title)
    );
    const visibleSheets = state.sheets.filter((sheet) =>
      !(
        isReportsMasterlistSource() &&
        normalizeHeader(sheet.properties?.title) ===
          normalizeHeader(MEMBER_REPORT_SEPARATED_SHEET_NAME)
      )
    );
    els.connectionLabel.textContent = `Connected: ${state.profile.username}`;
    document.querySelector(".status-dot").classList.add("online");
    els.sheetSelect.innerHTML = "";
    if (
      isSilMasterlistSource() &&
      !state.sheets.some((sheet) =>
        normalizeHeader(sheet.properties.title) === normalizeHeader(SIL_SHEET_NAME)
      )
    ) {
      setSelectPlaceholder(els.sheetSelect, "Requested SIL tab not assigned");
      showEmptyState(
        "SIL tab not assigned",
        `Ask your master administrator to include "${SIL_SHEET_NAME}" in this dashboard assignment.`,
      );
      return false;
    }
    if (!visibleSheets.length) {
      setSelectPlaceholder(els.sheetSelect, "No configured tabs found");
      showEmptyState("No configured tabs found", "None of the tab names configured for this dashboard are available in the spreadsheet. Ask your administrator to update the assignment.");
      return false;
    }

    visibleSheets.forEach((sheet) => {
      const option = document.createElement("option");
      option.value = sheet.properties.title;
      option.textContent = sheet.properties.title;
      els.sheetSelect.appendChild(option);
    });
    els.sheetSelect.disabled = false;
    const savedName = state.sheetName;
    const preferredName = isSilMasterlistSource() ? SIL_SHEET_NAME : savedName;
    const matchingName = visibleSheets.find((sheet) =>
      normalizeHeader(sheet.properties.title) === normalizeHeader(preferredName)
    ) || visibleSheets.find((sheet) =>
      sheet.properties.title.toLowerCase() === savedName.toLowerCase()
    );
    els.sheetSelect.value = matchingName?.properties.title || visibleSheets[0]?.properties.title || "";
    return await selectSheet(els.sheetSelect.value, dataLoadId);
  } catch (error) {
    if (dataLoadId !== state.dataLoadId) return false;
    setSelectPlaceholder(els.sheetSelect, "Could not load sheets");
    els.connectionLabel.textContent = "Dashboard unavailable";
    document.querySelector(".status-dot").classList.remove("online");
    const message = error.message || "Could not load sheets from this spreadsheet";
    showEmptyState("Could not load sheets", message);
    toast(message);
    return false;
  }
}

async function selectSheet(name, dataLoadId) {
  cancelScheduledSearchRender();
  if (!name) return false;
  const ownsProgress = dataLoadId === undefined;
  if (ownsProgress) {
    dataLoadId = ++state.dataLoadId;
    startTableProgress();
  }
  if (state.sheetName !== name) {
    state.momDraftRows = [];
    resetMonitoringDateFilters();
    if (isAttendanceDashboard()) {
      els.attendanceFromDate.value = "";
      els.attendanceToDate.value = "";
      syncFormattedDatePicker(els.attendanceFromDate);
      syncFormattedDatePicker(els.attendanceToDate);
    }
  }
  state.sheetName = name;
  updateReportsDateFilterVisibility();
  updateMemberReportVisibility();
  updateCrudControls();
  els.searchInput.disabled = false;
  const loaded = await loadSheetData(dataLoadId);
  if (ownsProgress && dataLoadId === state.dataLoadId) {
    finishTableProgress(loaded);
  }
  return loaded;
}

async function loadSheetData(dataLoadId = state.dataLoadId) {
  if (!state.spreadsheetId || !state.sheetName) return false;
  let dashboardLoadWarning = "";
  els.dashboardLoadNotice.textContent = "";
  els.dashboardLoadNotice.classList.add("hidden");
  try {
    if (isMasterlistTemplateSheet()) {
      const now = new Date();
      const today = [
        now.getFullYear(),
        String(now.getMonth() + 1).padStart(2, "0"),
        String(now.getDate()).padStart(2, "0"),
      ].join("-");
      try {
        await api("masterlistRegularize", { sheetName: state.sheetName, today });
      } catch (error) {
        if (error.message !== "Unsupported spreadsheet action.") throw error;
        dashboardLoadWarning =
          "Masterlist data loaded, but automatic six-month status updates were skipped because the deployed spreadsheet service does not support them. Deploy the latest user-sheets Edge Function to restore automatic updates.";
      }
      if (dataLoadId !== state.dataLoadId) return false;
    }
    if (dashboardKey(state.activeDashboard) === "dashboard 1") {
      const now = new Date();
      const today = [
        now.getFullYear(),
        String(now.getMonth() + 1).padStart(2, "0"),
        String(now.getDate()).padStart(2, "0"),
      ].join("-");
      await api("momAdvance", { sheetName: state.sheetName, today });
      if (dataLoadId !== state.dataLoadId) return false;
    }
    const dropdownOptionsPromise = api("dropdownOptions", {
      sheetName: state.sheetName,
    }).then(
      (dropdownData) => ({ dropdownData }),
      (error) => ({ error }),
    );
    const data = await api("values", { sheetName: state.sheetName });
    if (dataLoadId !== state.dataLoadId) return false;
    state.selectedLeaveRows.clear();
    state.dashboardDropdownOptions = {};
    state.dashboardHiddenDropdownOptions = {};
    const values = data.values || [];
    state.displayRows = values;
    state.rawRows = Array.isArray(data.rawValues) ? data.rawValues : values;
    const statusCounts = data.masterlistStatusCounts;
    state.masterlistStatusCounts =
      statusCounts &&
        Number.isInteger(statusCounts.active) &&
        Number.isInteger(statusCounts.inactive)
        ? { active: statusCounts.active, inactive: statusCounts.inactive }
        : null;
    state.headerRowNumber = detectHeaderRow(values);
    state.headers = state.headerRowNumber
      ? (values[state.headerRowNumber - 1] || []).map((header) => String(header ?? "").trim())
      : [];
    while (state.headers.length && !state.headers[state.headers.length - 1]) state.headers.pop();
    const attendanceSubheaderRowNumber = isAttendanceGroupedDateSheet()
      ? getAttendanceDateSubheaderRowNumber()
      : -1;
    const isCustomPlantillaDataSheet = isManningAttendanceRelieverSheet() ||
      isManningCrossTrainingSheet();
    const displayedColumnIndexes = getVisibleColumns()
      .map((column) => column.index)
      .filter((index) => Number.isInteger(index) && index >= 0);
    const plantillaEmpCodeIndex = isCustomPlantillaDataSheet
      ? state.headers.findIndex((header) => normalizeHeader(header) === "empcode")
      : -1;
    state.rows = [];
    state.rowNumbers = [];
    state.momCurrentMeetingStartRowNumber = null;
    const isMom = dashboardKey(state.activeDashboard) === "dashboard 1";
    if (isMom && !state.momDraftRows.length) {
      state.momDraftRows = [createMomDraftRow()];
    } else if (!isMom) {
      state.momDraftRows = [];
    }
    if (state.headerRowNumber) {
      values.slice(state.headerRowNumber).forEach((row, index) => {
        const rowNumber = state.headerRowNumber + index + 1;
        if (isIdrSheet() && rowNumber === 9) return;
        if (rowNumber === attendanceSubheaderRowNumber) return;
        if (isMom && isMomCurrentMeetingMarkerRow(row)) {
          state.momCurrentMeetingStartRowNumber = rowNumber;
          return;
        }
        const rowHasData = isCustomPlantillaDataSheet &&
            plantillaEmpCodeIndex >= 0
          ? Boolean(String(row[plantillaEmpCodeIndex] ?? "").trim())
          : displayedColumnIndexes.length
          ? displayedColumnIndexes.some((columnIndex) =>
            String(row[columnIndex] ?? "").trim()
          )
          : row.some((cell) => String(cell ?? "").trim());
        if (rowHasData) {
          state.rows.push(row);
          state.rowNumbers.push(rowNumber);
        }
      });
    }
    state.rowIndexByReference = new Map(
      state.rows.map((row, index) => [row, index]),
    );
    updateMomWeekOptions();
    updateMonitoringWeekOptions();
    await Promise.all([
      loadManningReferenceEmployees(dataLoadId),
      loadMemberReportSeparatedSheet(dataLoadId),
      loadReportsClientRequiredByArea(dataLoadId),
    ]);
    if (dataLoadId !== state.dataLoadId) return false;
    updateSectionFilterOptions();
    updateSilYearOptions();
    updateIdrYearOptions();
    updateAttendanceDateDefaults();
    const dataWarnings = [];
    if (isEmployeeSummarySheet() || isSilMasterlistSheet() || isAttendanceDashboard()) {
      const missingHeaders = isSilMasterlistSheet()
        ? getSilColumns().filter((column) => column.index < 0).map((column) => column.label)
        : isAttendanceDashboard()
        ? getAttendanceMasterlistColumns().filter((column) => column.index < 0).map((column) => column.label)
        : isMasterlistDashboard()
        ? getMasterlistColumns().filter((column) => column.index < 0).map((column) => column.label)
        : EMPLOYEE_SUMMARY_HEADERS.filter((header) => !state.headers.some((item) => normalizeHeader(item) === normalizeHeader(header)));
      if (missingHeaders.length) {
        const sheetLabel = isSilMasterlistSheet()
          ? "SIL sheet"
          : isAttendanceDashboard()
          ? "Attendance masterlist"
          : isMasterlistDashboard()
          ? "Masterlist sheet"
          : isConsolidatedSheet()
          ? "Consolidated sheet"
          : "Manning sheet";
        dataWarnings.push(`${sheetLabel} is missing columns: ${missingHeaders.join(", ")}`);
      }
    }
    if (isMasterlistDashboard() && !state.masterlistStatusCounts) {
      dataWarnings.push('Could not calculate active/inactive totals from "MASTERLIST TEMPLATE"!AQ6:AQ.');
    }
    if (isReportsMainFileReportSheet() && !getReportsDateColumns().length) {
      dataWarnings.push("The REPORT tab has no date headers in columns G:NN, so the From/To filters cannot filter date columns.");
    }
    if (state.manningReferenceIncompleteCodes.length) {
      const count = state.manningReferenceIncompleteCodes.length;
      dataWarnings.push(
        `${count} employee code${count === 1 ? "" : "s"} ${
          count === 1 ? "still has" : "still have"
        } blank AREA or POSITION data after checking the ATTENDANCE CROSS TRAINING row and MANNING reference.`,
      );
    }
    if (dataWarnings.length) toast(dataWarnings.join(" "));
    renderTable();
    if (dashboardLoadWarning) {
      els.dashboardLoadNotice.textContent = dashboardLoadWarning;
      els.dashboardLoadNotice.classList.remove("hidden");
    }
    void dropdownOptionsPromise.then((result) => {
      if (dataLoadId !== state.dataLoadId) return;
      if (result.error) {
        console.error("Could not load dashboard dropdown options:", result.error);
        const detail = result.error instanceof Error
          ? result.error.message
          : String(result.error);
        toast(`Dashboard data loaded, but custom dropdown options could not be loaded. ${detail}`);
        return;
      }
      state.dashboardDropdownOptions = result.dropdownData.options || {};
      state.dashboardHiddenDropdownOptions =
        result.dropdownData.hiddenOptions || {};
      syncDashboardDropdownControls();
    });
    els.connectionLabel.textContent = `Connected: ${state.profile.username}`;
    document.querySelector(".status-dot").classList.add("online");
    els.lastUpdated.textContent = new Date().toLocaleTimeString([], { hour: "2-digit", minute: "2-digit" });
    return true;
  } catch (error) {
    if (dataLoadId !== state.dataLoadId) return false;
    toast(error.message || "Could not load spreadsheet data");
    return false;
  }
}

async function loadManningReferenceEmployees(dataLoadId) {
  state.manningReferenceEmployees = new Map();
  state.manningReferenceIncompleteCodes = [];
  state.manningReferenceAreaOptions = [];
  state.manningReferencePositionOptions = [];
  const isCrossTraining = isManningCrossTrainingSheet();
  const isAttendanceReliever = isManningAttendanceRelieverSheet();
  if (!isCrossTraining && !isAttendanceReliever) return;

  const referenceSource = getManningReferenceSource();
  const referenceSheetName = referenceSource?.allowedSheets.find((name) =>
    ["manning", "manningsheet"].includes(normalizeHeader(name))
  );
  if (!referenceSource || !referenceSheetName) {
    throw new Error(
      'The MANNING reference spreadsheet "FG / FGSANDOVAL / TRANSPORT" is not assigned with its MANNING tab.',
    );
  }
  const data = await api("values", {
    spreadsheetId: referenceSource.spreadsheetId,
    sheetName: referenceSheetName,
  });
  if (dataLoadId !== state.dataLoadId) return;
  const values = Array.isArray(data.values) ? data.values : [];
  const headerRowNumber = detectHeaderRow(values);
  if (!headerRowNumber) {
    throw new Error("Could not find the header row in the MANNING reference sheet.");
  }
  const headers = values[headerRowNumber - 1] || [];
  const findColumnIndex = (aliases, label) => {
    const aliasSet = new Set(aliases.map(normalizeHeader));
    const matches = headers.flatMap((header, index) =>
      aliasSet.has(normalizeHeader(header)) ? [index] : []
    );
    if (matches.length !== 1) {
      throw new Error(
        `The MANNING reference sheet must contain exactly one ${label} column.`,
      );
    }
    return matches[0];
  };
  const empCodeIndex = findColumnIndex(
    ["EMPCODE", "EMPLOYEE CODE", "EMP CODE"],
    "EMPCODE",
  );
  const areaIndex = findColumnIndex(
    ["AREA ASSIGNMENT/SECTION", "AREA ASSIGNMENT", "AREA", "SECTION"],
    "AREA ASSIGNMENT/SECTION",
  );
  const positionIndex = findColumnIndex(["POSITION"], "POSITION");
  const areas = new Map();
  const positions = new Map();
  values.slice(headerRowNumber).forEach((row) => {
    const empCode = String(row[empCodeIndex] ?? "").trim().toUpperCase();
    if (!empCode) return;
    if (state.manningReferenceEmployees.has(empCode)) {
      throw new Error(
        `Employee code "${empCode}" appears more than once in the MANNING reference sheet.`,
      );
    }
    const area = String(row[areaIndex] ?? "").trim();
    const position = String(row[positionIndex] ?? "").trim();
    state.manningReferenceEmployees.set(empCode, { area, position });
    if (area && !areas.has(area.toUpperCase())) areas.set(area.toUpperCase(), area);
    if (position && !positions.has(position.toUpperCase())) {
      positions.set(position.toUpperCase(), position);
    }
  });
  state.manningReferenceAreaOptions = [...areas.values()];
  state.manningReferencePositionOptions = [...positions.values()];

  if (isAttendanceReliever) return;

  const targetEmpCodeIndexes = state.headers.flatMap((header, index) =>
    ["empcode", "employeecode"].includes(normalizeHeader(header))
      ? [index]
      : []
  );
  if (targetEmpCodeIndexes.length !== 1) {
    throw new Error(
      "The ATTENDANCE CROSS TRAINING tab must contain exactly one EMPCODE column.",
    );
  }
  const targetEmpCodeIndex = targetEmpCodeIndexes[0];
  const targetAreaIndex = getAreaAssignmentColumnIndexFor(state.headers);
  const targetPositionIndex = state.headers.findIndex((header) =>
    normalizeHeader(header) === "position"
  );
  state.manningReferenceIncompleteCodes = [
    ...new Set(
      state.rows
        .filter((row) => {
          const empCode = String(row[targetEmpCodeIndex] ?? "")
            .trim()
            .toUpperCase();
          if (!empCode) return false;
          return (
            !getDisplayedCrossTrainingFieldValue(
              row,
              targetAreaIndex,
              "areaassignmentsection",
            ).trim() ||
            !getDisplayedCrossTrainingFieldValue(
              row,
              targetPositionIndex,
              "position",
            ).trim()
          );
        })
        .map((row) =>
          String(row[targetEmpCodeIndex] ?? "").trim().toUpperCase()
        )
    ),
  ];
}

async function loadMemberReportSeparatedSheet(dataLoadId = state.dataLoadId) {
  state.memberReportSeparatedTable = null;
  state.memberReportNotice = "";
  if (
    !isReportsMasterlistMemberSheet() &&
    !(
      (state.masterlistSummaryOpen || state.masterlistAttritionOpen) &&
      isMasterlistTemplateSheet()
    )
  ) return;

  const separatedSheet = state.sheets.find((sheet) =>
    normalizeHeader(sheet.properties?.title) ===
      normalizeHeader(MEMBER_REPORT_SEPARATED_SHEET_NAME)
  );
  if (!separatedSheet) {
    state.memberReportNotice = isMasterlistTemplateSheet()
      ? 'The "SEPARATED*" tab is not available in this spreadsheet; inactive members will show "Reason not found".'
      : 'Add the "SEPARATED*" tab to this REPORTS dashboard assignment to show separation reasons.';
    return;
  }

  try {
    const data = await api("values", {
      sheetName: separatedSheet.properties.title,
    });
    if (dataLoadId !== state.dataLoadId) return;
    const values = Array.isArray(data.values) ? data.values : [];
    const headerRowNumber = detectHeaderRow(values);
    if (!headerRowNumber) {
      state.memberReportNotice =
        'Could not find headers on the "SEPARATED*" tab.';
      return;
    }

    const headers = (values[headerRowNumber - 1] || []).map((header) =>
      String(header ?? "").trim()
    );
    while (headers.length && !headers[headers.length - 1]) headers.pop();
    const rows = values.slice(headerRowNumber).filter((row) =>
      row.some((cell) => String(cell ?? "").trim())
    );
    state.memberReportSeparatedTable = { headers, rows };
  } catch (error) {
    if (dataLoadId !== state.dataLoadId) return;
    state.memberReportNotice =
      `Could not load the "SEPARATED*" tab. ${error.message || "Check that the tab is available to this dashboard."}`;
  }
}

async function loadReportsClientRequiredByArea(dataLoadId = state.dataLoadId) {
  state.reportsClientRequiredByArea = new Map();
  state.reportsClientRequiredNotice = "";
  if (!isReportsMainFileReportSheet()) return;

  const summarySheet = state.sheets.find((sheet) =>
    ["summary", "summarysheet"].includes(
      normalizeHeader(sheet.properties?.title),
    )
  );
  if (!summarySheet) {
    state.reportsClientRequiredNotice =
      'The "SUMMARY" tab is not assigned to this REPORTS dashboard.';
    return;
  }

  try {
    const data = await api("values", {
      sheetName: summarySheet.properties.title,
    });
    if (dataLoadId !== state.dataLoadId) return;
    const values = Array.isArray(data.values) ? data.values : [];
    const headerRowNumber = detectHeaderRow(values);
    if (!headerRowNumber) {
      state.reportsClientRequiredNotice =
        'Could not find headers on the "SUMMARY" tab.';
      return;
    }

    const headers = (values[headerRowNumber - 1] || []).map((header) =>
      String(header ?? "").trim()
    );
    const areaIndex = getAreaAssignmentColumnIndexFor(headers);
    const clientRequiredIndex = findMemberReportColumnIndex(headers, [
      "CLIENT REQUIRED",
      "CLIENT REQUIREMENT",
      "CLIENT REQ",
      "CLIENT REQUIRED PER AREA ASSIGNMENT/SECTION",
      "CLIENT REQUIRED PER AREA",
    ]);
    if (areaIndex < 0 || clientRequiredIndex < 0) {
      state.reportsClientRequiredNotice = areaIndex < 0
        ? 'The "SUMMARY" tab needs an AREA ASSIGNMENT/SECTION column.'
        : 'The "SUMMARY" tab needs a CLIENT REQUIRED column.';
      return;
    }

    const conflictingAreaKeys = new Set();
    const conflictingAreas = [];
    values.slice(headerRowNumber).forEach((row) => {
      const key = normalizeAreaAssignment(row[areaIndex]);
      const clientRequired = String(row[clientRequiredIndex] ?? "").trim();
      if (!key || !clientRequired || conflictingAreaKeys.has(key)) return;
      if (!state.reportsClientRequiredByArea.has(key)) {
        state.reportsClientRequiredByArea.set(key, clientRequired);
      } else if (state.reportsClientRequiredByArea.get(key) !== clientRequired) {
        state.reportsClientRequiredByArea.delete(key);
        conflictingAreaKeys.add(key);
        conflictingAreas.push(String(row[areaIndex] ?? "").trim());
      }
    });
    if (conflictingAreas.length) {
      const listedAreas = conflictingAreas.slice(0, 5).join(", ");
      const additionalCount = conflictingAreas.length - 5;
      state.reportsClientRequiredNotice =
        `Conflicting CLIENT REQUIRED values were found on the SUMMARY tab for: ${listedAreas}${
          additionalCount > 0 ? ` and ${additionalCount} more` : ""
        }. These values are not shown.`;
    }
  } catch (error) {
    if (dataLoadId !== state.dataLoadId) return;
    state.reportsClientRequiredNotice =
      `Could not load client requirements from the "SUMMARY" tab. ${error.message || "Check the tab assignment and try again."}`;
  }
}

function startTableProgress() {
  clearInterval(state.tableProgressTimer);
  clearTimeout(state.tableProgressHideTimer);
  state.tableProgress = 0;
  updateTableProgress();
  els.tableLoading.classList.remove("hidden");
  els.tableProgressBar.classList.remove("is-indeterminate");
  state.tableProgressTimer = window.setInterval(() => {
    state.tableProgress = Math.min(90, state.tableProgress + 2);
    updateTableProgress();
    if (state.tableProgress === 90) {
      clearInterval(state.tableProgressTimer);
      state.tableProgressTimer = null;
    }
  }, 180);
}

function finishTableProgress(success) {
  clearInterval(state.tableProgressTimer);
  state.tableProgressTimer = null;
  if (!success) {
    els.tableLoading.classList.add("hidden");
    state.tableProgress = 0;
    updateTableProgress();
    return;
  }

  state.tableProgress = 100;
  updateTableProgress();
  state.tableProgressHideTimer = window.setTimeout(() => {
    els.tableLoading.classList.add("hidden");
    state.tableProgress = 0;
    updateTableProgress();
    state.tableProgressHideTimer = null;
  }, 400);
}

function updateTableProgress() {
  const progress = state.tableProgress;
  const isFinishing = progress === 90;
  els.tableLoadingLabel.textContent = isFinishing
    ? "Finishing load"
    : "Reloading table";
  els.tableProgressPercent.textContent = isFinishing
    ? "Almost done"
    : `${progress}%`;
  els.tableProgressBar.classList.toggle("is-indeterminate", isFinishing);
  els.tableProgressBar.firstElementChild.style.width = `${progress}%`;
  els.tableProgressBar.setAttribute("aria-valuenow", String(progress));
}

function setSelectPlaceholder(select, text) {
  select.innerHTML = "";
  const option = document.createElement("option");
  option.value = "";
  option.textContent = text;
  option.selected = true;
  select.appendChild(option);
  select.disabled = true;
}

function showEmptyState(title, message) {
  els.emptyState.querySelector("h2").textContent = title;
  els.emptyState.querySelector("p").textContent = message;
  els.emptyState.classList.remove("hidden");
}

function clearTableData() {
  state.selectedLeaveRows.clear();
  els.emptyState.classList.add("hidden");
  els.dashboardLoadNotice.textContent = "";
  els.dashboardLoadNotice.classList.add("hidden");
  state.headerRowNumber = 0;
  state.headers = [];
  state.rows = [];
  state.rowIndexByReference = new Map();
  state.rawRows = [];
  state.displayRows = [];
  state.masterlistStatusCounts = null;
  state.rowNumbers = [];
  state.memberReportSeparatedTable = null;
  state.memberReportNotice = "";
  state.masterlistSummaryOpen = false;
  state.masterlistAttritionOpen = false;
  state.reportsClientRequiredByArea = new Map();
  state.reportsClientRequiredNotice = "";
  state.momCurrentMeetingStartRowNumber = null;
  state.momDraftRows = [];
  state.tardinessArchiveMode = false;
  state.tardinessArchiveName = "";
  els.dashboardTitle.textContent = dashboardTitle(state.activeDashboard);
  els.tableHead.innerHTML = "";
  els.tableBody.innerHTML = "";
  els.momCurrentMeetingHead.replaceChildren();
  els.momCurrentMeetingBody.replaceChildren();
  els.summaryReportHead.replaceChildren();
  els.summaryReportBody.replaceChildren();
  els.summaryReportLegend.replaceChildren();
  els.summaryReportNotice.textContent = "";
  els.summaryReportNotice.classList.add("hidden");
  const isSummaryReport = isReportsMainFileReportSheet();
  const isMomDashboard = dashboardKey(state.activeDashboard) === "dashboard 1";
  els.tableSearchWrap.classList.toggle(
    "hidden",
    isSummaryReport || isMomDashboard,
  );
  els.summaryReportButton.classList.toggle(
    "hidden",
    !isSummaryReport && !isMomDashboard,
  );
  els.summaryReportButton.textContent = isMomDashboard
    ? "WEEKLY SUMMARY REPORT"
    : "SUMMARY REPORT";
  els.tableCard.classList.toggle("reports-summary-table-card", isSummaryReport);
  els.activeMemberTotalHC.textContent = "0";
  els.inactiveMemberTotalHC.textContent = "0";
  els.activeMemberReportBody.replaceChildren();
  els.inactiveMemberReportBody.replaceChildren();
  updateMemberReportVisibility();
  updateSectionFilterOptions();
  updateDashboardStats([]);
  els.lastUpdated.textContent = "—";
  els.searchInput.disabled = true;
  updateCrudControls();
  updateRefreshButton();
}

function updateRefreshButton() {
  els.refreshButton.disabled = state.isRefreshing || state.savingMomRows ||
    state.savingMomCells > 0 || state.savingTardinessEntry ||
    state.savingAbsentDetails ||
    state.readingTardinessUpload || state.validatingTardinessUpload ||
    state.savingTardinessUpload ||
    state.savingTardinessBackup ||
    state.loadingTardinessArchives ||
    !getActiveSource();
  els.refreshButtonLabel.textContent = state.isRefreshing ? "Refreshing..." : "Refresh";
}

async function checkForAppAssetUpdates() {
  if (
    !navigator.onLine ||
    state.checkingAppAssets ||
    Date.now() - state.lastAppAssetCheckAt < 60 * 1000
  ) return;
  state.checkingAppAssets = true;
  try {
    const assetRevisions = await Promise.all(APP_UPDATE_ASSETS.map(async (asset) => {
      const url = new URL(asset, window.location.href);
      const response = await fetch(url, { method: "HEAD", cache: "no-store" });
      if (!response.ok) throw new Error(`Update check failed for ${url.pathname}: HTTP ${response.status}`);
      return [
        url.pathname + url.search,
        response.headers.get("etag") || "",
        response.headers.get("last-modified") || "",
        response.headers.get("content-length") || ""
      ].join(":");
    }));
    state.lastAppAssetCheckAt = Date.now();
    const revision = assetRevisions.join("|");
    const previousRevision = localStorage.getItem(STORAGE.appRevision);
    localStorage.setItem(STORAGE.appRevision, revision);
    if (previousRevision && previousRevision !== revision) reloadForAppUpdate();
  } catch (error) {
    console.error("App asset update check failed:", error);
  } finally {
    state.checkingAppAssets = false;
  }
}

function reloadForAppUpdate() {
  if (
    state.manningSectionSummaryOpen ||
    state.manningSummarySaveCount > 0 ||
    state.changingPassword || els.changePasswordDialog.open ||
    els.rowDialog.open || els.mikaUploadDialog.open ||
    els.tardinessUploadDialog.open || els.tardinessUploadSuccessDialog.open ||
    els.tardinessArchiveDialog.open ||
    els.summaryReportDialog.open || els.areaHeadcountDialog.open ||
    els.leaveSummaryDialog.open ||
    els.idrSummaryDialog.open ||
    els.qualifyDialog.open ||
    els.qualifyManualDialog.open ||
    els.qualifySummaryDialog.open ||
    els.attendanceSummaryDialog.open ||
    els.tardinessSummaryDialog.open || els.tardinessEntryDialog.open ||
    els.noticeDialog.open || els.dropdownOptionsDialog.open ||
    els.confirmDialog.open ||
    state.isRefreshing || state.savingRow || state.savingMikaUpload ||
    state.savingTardinessUpload ||
    state.savingTardinessBackup ||
    state.loadingTardinessArchives ||
    state.deletingRow ||
    state.savingMomRows || state.savingMomCells > 0 ||
    state.savingTardinessEntry || state.savingDropdownOption ||
    state.isAttendanceSummaryLoading
  ) {
    state.appUpdatePending = true;
    toast("An update is ready and will apply after you finish this task.");
    return;
  }
  window.location.reload();
}

function applyPendingAppUpdate() {
  if (
    !state.appUpdatePending || state.isRefreshing || state.savingRow ||
    state.savingMikaUpload ||
    state.manningSummarySaveCount > 0 ||
    state.changingPassword ||
    state.deletingRow || state.savingMomRows || state.savingMomCells > 0
    || state.savingTardinessEntry || state.savingDropdownOption ||
    state.savingTardinessUpload ||
    state.savingTardinessBackup || state.loadingTardinessArchives ||
    state.isAttendanceSummaryLoading || state.savingAbsentDetails
  ) return;
  if (
    state.manningSectionSummaryOpen ||
    els.changePasswordDialog.open ||
    els.rowDialog.open || els.mikaUploadDialog.open ||
    els.tardinessUploadDialog.open || els.tardinessUploadSuccessDialog.open ||
    els.tardinessArchiveDialog.open ||
    els.summaryReportDialog.open || els.areaHeadcountDialog.open ||
    els.leaveSummaryDialog.open ||
    els.idrSummaryDialog.open ||
    els.qualifyDialog.open ||
    els.qualifyManualDialog.open ||
    els.qualifySummaryDialog.open ||
    els.attendanceSummaryDialog.open ||
    els.tardinessSummaryDialog.open || els.tardinessEntryDialog.open ||
    els.noticeDialog.open || els.dropdownOptionsDialog.open ||
    els.confirmDialog.open
  ) return;
  state.appUpdatePending = false;
  window.location.reload();
}

function detectHeaderRow(values) {
  let bestRowNumber = 0;
  let bestScore = 1;
  const rowsToScan = Math.min(values.length, 50);

  for (let index = 0; index < rowsToScan; index++) {
    const labels = (values[index] || [])
      .map((cell) => String(cell ?? "").trim())
      .filter((cell) => cell && cell.length <= 80 && !/^(?:[-+]?\d[\d,]*(?:\.\d+)?|https?:\/\/|[^\s@]+@[^\s@]+\.[^\s@]+|\d{1,4}[-/.]\d{1,2}[-/.]\d{1,4})$/i.test(cell));
    // The widest row of distinct short text is the best header candidate; ties keep the earliest row.
    const score = new Set(labels.map((label) => label.toLowerCase())).size;
    if (score > bestScore) {
      bestScore = score;
      bestRowNumber = index + 1;
    }
  }

  return bestRowNumber;
}

function getDashboardHeadcountColumnIndexes(headers = state.headers) {
  const normalizedHeaders = headers.map(normalizeHeader);
  const employeeCodeIndex = normalizedHeaders.findIndex((header) =>
    ["empcode", "employeecode", "employeeid", "employeeidno", "empid"]
      .includes(header)
  );
  const employeeNameIndex = normalizedHeaders.findIndex((header) =>
    [
      "fullname",
      "employeename",
      "employeesname",
      "staffname",
      "personnelname",
      "responsible",
      "personincharge",
      "assignedto",
      "name",
    ].includes(header)
  );
  return { employeeCodeIndex, employeeNameIndex };
}

function getDashboardHeadcountIdentity(row, employeeCodeIndex, employeeNameIndex) {
  const employeeCode = employeeCodeIndex >= 0
    ? String(row[employeeCodeIndex] ?? "").trim().toUpperCase()
    : "";
  const employeeName = employeeNameIndex >= 0
    ? String(row[employeeNameIndex] ?? "").trim().toUpperCase()
    : "";
  return employeeCode
    ? `CODE:${employeeCode}`
    : employeeName
    ? `NAME:${employeeName}`
    : "";
}

function countDashboardHeadcount(rows, headers = state.headers) {
  const { employeeCodeIndex, employeeNameIndex } =
    getDashboardHeadcountColumnIndexes(headers);
  if (employeeCodeIndex < 0 && employeeNameIndex < 0) return null;

  const employees = new Set();
  rows.forEach((row) => {
    const key = getDashboardHeadcountIdentity(
      row,
      employeeCodeIndex,
      employeeNameIndex,
    );
    if (key) employees.add(key);
  });
  return employees.size;
}

function hasManningAreaHeadcountColumns() {
  const { employeeCodeIndex, employeeNameIndex } =
    getDashboardHeadcountColumnIndexes();
  return dashboardKey(state.activeDashboard) === "manning" &&
    getAreaAssignmentColumnIndexFor(state.headers) >= 0 &&
    (employeeCodeIndex >= 0 || employeeNameIndex >= 0);
}

function getDashboardHeadcountsByArea(rows, headers = state.headers) {
  const areaIndex = getAreaAssignmentColumnIndexFor(headers);
  const { employeeCodeIndex, employeeNameIndex } =
    getDashboardHeadcountColumnIndexes(headers);
  if (areaIndex < 0 || (employeeCodeIndex < 0 && employeeNameIndex < 0)) {
    return null;
  }

  const areas = new Map();
  rows.forEach((row) => {
    const employeeKey = getDashboardHeadcountIdentity(
      row,
      employeeCodeIndex,
      employeeNameIndex,
    );
    if (!employeeKey) return;

    const area = String(getDisplayedAreaAssignment(row, areaIndex) ?? "")
      .trim()
      .replace(/\s+/g, " ");
    const areaKey = normalizeAreaAssignment(area) || "__unassigned__";
    if (!areas.has(areaKey)) {
      areas.set(areaKey, {
        label: area || "NO AREA/SECTION",
        employees: new Set(),
      });
    }
    areas.get(areaKey).employees.add(employeeKey);
  });

  return [...areas.values()]
    .map(({ label, employees }) => ({ label, count: employees.size }))
    .sort((left, right) =>
      left.label.toLocaleLowerCase().localeCompare(
        right.label.toLocaleLowerCase(),
      )
    );
}

function renderManningAreaHeadcountChart(rows) {
  const areaHeadcounts = getDashboardHeadcountsByArea(rows);
  const colors = [
    "#65a30d",
    "#10b981",
    "#0891b2",
    "#2563eb",
    "#7c3aed",
    "#db2777",
    "#e11d48",
    "#ea580c",
    "#ca8a04",
    "#0f766e",
  ];
  const slices = (areaHeadcounts || []).map(({ label, count }) => ({
    label,
    value: count,
  }));
  const colorByLabel = new Map(
    slices.map(({ label }, index) => [
      label,
      colors[index % colors.length],
    ]),
  );
  render3dPieChart(
    els.areaHeadcountChart,
    els.areaHeadcountChartLegend,
    slices,
    colorByLabel,
    areaHeadcounts === null
      ? "AREA/SECTION OR EMPLOYEE DATA NOT AVAILABLE"
      : "NO HEADCOUNT DATA",
    "Interactive three-dimensional headcount by area or section",
    undefined,
    false,
  );
}

function updateDashboardStats(visibleRows = filteredRows()) {
  const isSilReport = isSilMasterlistSheet();
  const isSilDashboard = dashboardKey(state.activeDashboard) === "sil";
  const isReportsSil = isReportsSilSheet();
  const isAttendance = isAttendanceDashboard();
  const hasAttendanceSources = state.sources.some((source) =>
    dashboardKey(source.category) === "attendance"
  );
  const isReportsDashboard = state.activeDashboard === "others" ||
    dashboardKey(state.activeDashboard) === "reports";
  const isMomDashboard = dashboardKey(state.activeDashboard) === "dashboard 1";
  const isTardinessDashboard = isTardinessSummaryDashboard();
  const hasDashboardHeadcount = isDataDashboard(state.activeDashboard);
  const showManningAreaHeadcount = hasManningAreaHeadcountColumns();
  const showHeadcountOnly = isSilDashboard || isSilReport || isAttendance ||
    isMomDashboard || isTardinessDashboard;
  const hasInlineHeadcount = showHeadcountOnly;
  els.visibleCountLabel.textContent = "Visible rows";
  els.visibleCountLabel.classList.toggle("hidden", showManningAreaHeadcount);
  els.visibleCount.classList.toggle("hidden", showManningAreaHeadcount);
  els.areaHeadcountButton.classList.toggle(
    "hidden",
    !showManningAreaHeadcount,
  );
  els.visibleCountCard.classList.toggle(
    "area-headcount-card",
    showManningAreaHeadcount,
  );
  if (showManningAreaHeadcount && els.areaHeadcountDialog.open) {
    renderManningAreaHeadcountChart(visibleRows);
  }
  els.tableToolbar.classList.toggle(
    "tardiness-table-toolbar",
    isTardinessDashboard,
  );
  els.tableSearchWrap.classList.toggle(
    "hidden",
    isReportsMainFileReportSheet() || isMomDashboard,
  );
  els.attendanceSummaryButton.classList.toggle(
    "hidden",
    !isAttendance || !hasAttendanceSources,
  );
  els.attendanceSummaryButton.disabled = state.isAttendanceSummaryLoading;
  els.momSummaryStats.classList.toggle("hidden", !isMomDashboard);
  els.tardinessSummaryAction.classList.toggle("hidden", !isTardinessDashboard);
  if (isMomDashboard) updateMomSummary(visibleRows);
  els.statsGrid.classList.toggle(
    "hidden",
    isReportsDashboard || !hasDashboardHeadcount || hasInlineHeadcount,
  );
  els.statsGrid.classList.toggle("headcount-only", showHeadcountOnly);
  els.statsGrid.classList.toggle(
    "manning-area-headcount",
    showManningAreaHeadcount,
  );
  els.dashboardHeadcountCard.classList.toggle(
    "hidden",
    !hasDashboardHeadcount || hasInlineHeadcount,
  );
  els.totalCountCard.classList.toggle(
    "hidden",
    showHeadcountOnly || showManningAreaHeadcount,
  );
  els.visibleCountCard.classList.toggle("hidden", showHeadcountOnly);
  els.lastUpdatedCard.classList.toggle("hidden", showHeadcountOnly);
  const headcount = countDashboardHeadcount(visibleRows);
  const headcountValue = headcount === null
    ? "—"
    : String(headcount);
  els.dashboardHeadcount.textContent = headcountValue;
  els.silReportHeadcount.textContent = headcountValue;
  els.attendanceToolbarHeadcountValue.textContent = headcountValue;
  els.momSummaryHeadcount.textContent = headcountValue;
  els.attendanceToolbarHeadcount.classList.toggle(
    "hidden",
    !isAttendance && !isTardinessDashboard,
  );
  els.tableCard.classList.toggle("attendance-table", isAttendance);
  els.tableCard.classList.toggle("mom-table", isMomDashboard);
  els.silReportPanel.classList.toggle("hidden", !isSilReport);
  els.reportsSilChartPanel.classList.toggle("hidden", !isReportsSil);
  if (isSilReport) updateSilReportTotal(visibleRows);
  if (isReportsSil) renderReportsSilChart(visibleRows);

  if (isMasterlistDashboard()) {
    els.totalCountLabel.textContent = "TOTAL ACTIVE";
    els.visibleCountLabel.textContent = "TOTAL INACTIVE";
    const counts = state.masterlistStatusCounts;
    els.totalCount.textContent = counts ? String(counts.active) : state.headers.length ? "—" : "0";
    els.visibleCount.textContent = counts ? String(counts.inactive) : state.headers.length ? "—" : "0";
    return;
  }

  if (isLeaveMonitoringSheet()) {
    els.totalCountLabel.textContent = "TOTAL LEAVE REQUESTS";
    els.visibleCountLabel.textContent = "TOTAL LEAVE DAYS";
    const leaveDaysIndex = state.headers.findIndex((header) =>
      normalizeHeader(header) === "noofdays"
    );
    const totalLeaveDays = leaveDaysIndex < 0
      ? 0
      : state.rows.reduce((total, row) => {
        const value = Number(row[leaveDaysIndex]);
        return total + (Number.isFinite(value) && value > 0 ? value : 0);
      }, 0);
    els.totalCount.textContent = String(state.rows.length);
    els.visibleCount.textContent = String(totalLeaveDays);
    return;
  }

  els.totalCountLabel.textContent = "Total apps";
  els.visibleCountLabel.textContent = "Visible rows";
  els.totalCount.textContent = String(state.rows.length);
  els.visibleCount.textContent = String(visibleRows.length);
}

function renderLeaveMonitoringSummary() {
  els.leaveSummaryNotice.textContent = "";
  els.leaveSummaryNotice.classList.add("hidden");
  els.leaveTypeSummaryHead.replaceChildren();
  els.leaveTypeSummaryBody.replaceChildren();
  els.leaveStatusSummaryHead.replaceChildren();
  els.leaveStatusSummaryBody.replaceChildren();
  render3dPieChart(
    els.leaveSummaryChart,
    els.leaveSummaryChartLegend,
    [],
    new Map(),
    "NO LEAVE REQUEST DATA",
    "Three-dimensional pie chart of leave statuses",
  );

  const getIndex = (aliases) => state.headers.findIndex((header) =>
    aliases.includes(normalizeHeader(header))
  );
  const areaIndex = getIndex([
    "sectionbldg",
    "sectionbuilding",
    "section",
    "area",
    "areaassignmentsection",
  ]);
  const leaveTypeIndex = getIndex(["leavetype", "typeofleave"]);
  const statusIndex = getIndex(["status"]);
  const approverIndex = getIndex([
    "approvebyint",
    "approvedbyint",
    "approveby",
    "approvedby",
  ]);
  const missingColumns = [
    areaIndex < 0 ? "AREA/SECTION BLDG" : "",
    leaveTypeIndex < 0 ? "LEAVE TYPE" : "",
    statusIndex < 0 ? "STATUS" : "",
  ].filter(Boolean);
  if (missingColumns.length) {
    els.leaveSummaryNotice.textContent =
      `The summary could not find these required columns: ${missingColumns.join(", ")}.`;
    els.leaveSummaryNotice.classList.remove("hidden");
    return;
  }

  const leaveTypes = new Map();
  [...LEAVE_TYPE_OPTIONS, ...getDashboardDropdownOptionValues(
    "leavetype",
    LEAVE_TYPE_OPTIONS,
  )].forEach((value) => {
    const label = String(value).trim();
    const key = normalizeHeader(label);
    if (key && !leaveTypes.has(key)) leaveTypes.set(key, label);
  });
  const statuses = ["APPROVED", "PENDING", "CANCELLED", "DISAPPROVED"];
  const groups = new Map();
  const normalizeStatus = (value) => {
    const status = normalizeHeader(value);
    return status === "dissapproved" ? "disapproved" : status;
  };
  const addApprover = (map, value) => {
    const name = String(value ?? "").trim();
    const key = normalizeHeader(name);
    if (name && key && !map.has(key)) map.set(key, name);
  };

  state.rows.forEach((row) => {
    const area = String(row[areaIndex] ?? "").trim() || "(NO AREA)";
    const areaKey = normalizeHeader(area);
    if (!groups.has(areaKey)) {
      groups.set(areaKey, {
        area,
        recordCount: 0,
        leaveTypeCounts: new Map(),
        statusCounts: new Map(statuses.map((status) => [
          normalizeHeader(status),
          0,
        ])),
        approvedNames: new Map(),
      });
    }

    const group = groups.get(areaKey);
    group.recordCount += 1;
    const leaveType = String(row[leaveTypeIndex] ?? "").trim();
    const leaveTypeKey = normalizeHeader(leaveType);
    if (leaveTypeKey) {
      if (!leaveTypes.has(leaveTypeKey)) leaveTypes.set(leaveTypeKey, leaveType);
      group.leaveTypeCounts.set(
        leaveTypeKey,
        (group.leaveTypeCounts.get(leaveTypeKey) || 0) + 1,
      );
    }

    const statusKey = normalizeStatus(row[statusIndex]);
    if (group.statusCounts.has(statusKey)) {
      group.statusCounts.set(statusKey, group.statusCounts.get(statusKey) + 1);
    }
    if (approverIndex >= 0 && statusKey === "approved") {
      addApprover(group.approvedNames, row[approverIndex]);
    }
  });

  const orderedTypes = [...leaveTypes.entries()];
  const typeTotals = new Map(orderedTypes.map(([key]) => [key, 0]));
  const statusTotals = new Map(statuses.map((status) => [
    normalizeHeader(status),
    0,
  ]));
  const appendCell = (row, value, isHeader = false) => {
    const cell = document.createElement(isHeader ? "th" : "td");
    if (isHeader) cell.scope = "col";
    cell.textContent = String(value);
    row.appendChild(cell);
  };
  const appendNames = (names) => [...names.values()]
    .sort((first, second) => first.localeCompare(second, undefined, {
      sensitivity: "base",
    }))
    .join(", ") || "—";
  const appendHeader = (head, labels) => {
    const row = document.createElement("tr");
    labels.forEach((label) => appendCell(row, label, true));
    head.appendChild(row);
  };
  const appendTotalsRow = (body, values) => {
    const row = document.createElement("tr");
    row.className = "leave-summary-total-row";
    values.forEach((value) => appendCell(row, value));
    body.appendChild(row);
  };

  appendHeader(els.leaveTypeSummaryHead, [
    "AREA",
    ...orderedTypes.map(([, label]) => label),
    "TOTAL",
  ]);
  appendHeader(els.leaveStatusSummaryHead, [
    "AREA",
    ...statuses,
    "TOTAL",
    "APPROVED BY",
  ]);

  const totalLeaveRequests = state.rows.length;
  [...groups.values()]
    .sort((first, second) => first.area.localeCompare(second.area, undefined, {
      sensitivity: "base",
    }))
    .forEach((group) => {
      const typeRow = document.createElement("tr");
      appendCell(typeRow, group.area);
      orderedTypes.forEach(([key]) => {
        const count = group.leaveTypeCounts.get(key) || 0;
        typeTotals.set(key, typeTotals.get(key) + count);
        appendCell(typeRow, count);
      });
      appendCell(typeRow, group.recordCount);
      els.leaveTypeSummaryBody.appendChild(typeRow);

      const statusRow = document.createElement("tr");
      appendCell(statusRow, group.area);
      statuses.forEach((status) => {
        const key = normalizeHeader(status);
        const count = group.statusCounts.get(key) || 0;
        statusTotals.set(key, statusTotals.get(key) + count);
        appendCell(statusRow, count);
      });
      appendCell(statusRow, group.recordCount);
      appendCell(statusRow, appendNames(group.approvedNames));
      els.leaveStatusSummaryBody.appendChild(statusRow);
    });

  appendTotalsRow(els.leaveTypeSummaryBody, [
    "TOTAL",
    ...orderedTypes.map(([key]) => typeTotals.get(key)),
    totalLeaveRequests,
  ]);
  appendTotalsRow(els.leaveStatusSummaryBody, [
    "TOTAL",
    ...statuses.map((status) => statusTotals.get(normalizeHeader(status))),
    totalLeaveRequests,
    "",
  ]);
  const leaveStatusColors = new Map([
    ["APPROVED", "#86efac"],
    ["PENDING", "#fbbf24"],
    ["CANCELLED", "#94a3b8"],
    ["DISAPPROVED", "#ef4444"],
  ]);
  const leaveStatusSlices = statuses
    .map((label) => ({
      label,
      value: statusTotals.get(normalizeHeader(label)),
    }))
    .filter(({ value }) => value > 0);
  const leaveStatusTotal = leaveStatusSlices.reduce(
    (sum, { value }) => sum + value,
    0,
  );
  render3dPieChart(
    els.leaveSummaryChart,
    els.leaveSummaryChartLegend,
    leaveStatusSlices,
    leaveStatusColors,
    "NO LEAVE REQUEST DATA",
    `Three-dimensional pie chart of leave statuses, total ${leaveStatusTotal}`,
  );
}

function addManningSectionCounts(request, payload, counts) {
  const values = Array.isArray(payload?.values) ? payload.values : [];
  const headerRowNumber = detectHeaderRow(values);
  if (!headerRowNumber) {
    throw new Error(`Could not find a header row in "${request.sheetName}".`);
  }
  const headers = values[headerRowNumber - 1] || [];
  let sectionIndexes = headers.flatMap((header, index) =>
    [
      "section",
      "sectionbldg",
      "sectionbuilding",
      "sectionarea",
      "areaassignmentsection",
      "areaassignment",
    ].includes(normalizeHeader(header))
      ? [index]
      : []
  );
  if (!sectionIndexes.length) {
    sectionIndexes = headers.flatMap((header, index) =>
      normalizeHeader(header) === "area" ? [index] : []
    );
  }
  if (sectionIndexes.length !== 1) {
    throw new Error(
      `"${request.sheetName}" must have exactly one SECTION/AREA ASSIGNMENT column.`,
    );
  }
  const employeeIndexes = headers.flatMap((header, index) =>
    [
      "empcode",
      "emploc",
      "employeecode",
      "empid",
      "employeeid",
      "fullname",
      "employeename",
      "empname",
      "staffname",
      "name",
      "position",
    ].includes(normalizeHeader(header))
      ? [index]
      : []
  );
  const empCodeAliases = new Set(
    ATTENDANCE_MASTERLIST_COLUMNS.find((column) =>
      column.label === "EMPCODE"
    ).aliases.map(normalizeHeader),
  );
  const empCodeIndexes = headers.flatMap((header, index) =>
    empCodeAliases.has(normalizeHeader(header)) ? [index] : []
  );
  if (!employeeIndexes.length) {
    throw new Error(
      `"${request.sheetName}" must have an employee code, name, or position column.`,
    );
  }
  if (empCodeIndexes.length !== 1) {
    throw new Error(
      `"${request.sheetName}" must have exactly one EMPCODE column to calculate ACTIVE counts.`,
    );
  }

  const sectionIndex = sectionIndexes[0];
  const activeEmployeeCodesBySection = new Map();
  for (let rowIndex = headerRowNumber; rowIndex < values.length; rowIndex += 1) {
    const row = values[rowIndex] || [];
    const section = String(row[sectionIndex] ?? "").trim();
    if (
      !section ||
      !employeeIndexes.some((index) => String(row[index] ?? "").trim())
    ) continue;
    const key = normalizeHeader(section);
    const existing = counts.get(key);
    counts.set(key, {
      section: existing?.section || section,
      count: (existing?.count || 0) + 1,
      active: existing?.active || 0,
    });
    const empCode = String(row[empCodeIndexes[0]] ?? "").trim().toUpperCase();
    if (!empCode) continue;
    if (!activeEmployeeCodesBySection.has(key)) {
      activeEmployeeCodesBySection.set(key, new Set());
    }
    activeEmployeeCodesBySection.get(key).add(empCode);
  }
  activeEmployeeCodesBySection.forEach((employeeCodes, key) => {
    const sectionCount = counts.get(key);
    if (sectionCount) sectionCount.active = employeeCodes.size;
  });
}

function getManningSummaryTotalRequired(counts, edits) {
  return [...counts.keys()].reduce((total, key) => {
    const clientRequired = counts.get(key)?.count || 0;
    const seasonalInput = String(edits[key]?.[3] ?? "").replace(/,/g, "");
    const seasonalRequired = Number(seasonalInput);
    return total + clientRequired + (
      Number.isFinite(seasonalRequired) ? seasonalRequired : 0
    );
  }, 0);
}

async function loadManningSectionSummarySource(loadToken) {
  const source = state.sources.find((item) =>
    dashboardKey(item.category) === "manning"
  );
  if (!source) {
    throw new Error("The MANNING dashboard is not assigned to this account.");
  }
  let payload;
  try {
    payload = await api("manningSectionSummaryValues", {
      category: source.category,
      spreadsheetId: source.spreadsheetId,
    });
  } catch (error) {
    if (
      error instanceof Error &&
      error.message.includes("Unsupported spreadsheet action")
    ) {
      throw new Error(
        "The deployed user-sheets function does not support Manning summary reads yet. Deploy the updated function, then reload.",
      );
    }
    throw error;
  }
  if (loadToken !== state.manningSummaryLoadToken) return null;
  return { source, payload };
}

async function loadManningSectionCounts(source, payload) {
  state.manningRequirementsLoaded = false;
  state.manningRequirementsError = "";
  const counts = new Map();
  const sheetData = payload?.sheets?.[MANNING_SECTION_SUMMARY_MAIN_SHEET];
  if (!sheetData || !Array.isArray(sheetData.values)) {
    throw new Error(
      `No data was returned for "${MANNING_SECTION_SUMMARY_MAIN_SHEET}".`,
    );
  }
  addManningSectionCounts({
    source,
    sheetName: MANNING_SECTION_SUMMARY_MAIN_SHEET,
  }, sheetData, counts);
  state.manningRequirementsBySection = counts;
  state.manningRequirementsLoaded = true;
  return true;
}

function getManningSpecialAttendanceCounts(attendanceSheets) {
  const employeesBySection = new Map();
  const aliasesFor = (label) =>
    new Set(
      (ATTENDANCE_MASTERLIST_COLUMNS.find((column) =>
        column.label === label
      )?.aliases || []).map(normalizeHeader),
    );
  const areaAliases = aliasesFor("AREA");
  const empCodeAliases = aliasesFor("EMPCODE");

  attendanceSheets.forEach((sheet) => {
    const headerRowNumber = detectHeaderRow(sheet.values);
    if (!headerRowNumber) {
      throw new Error(`Could not find a header row in "${sheet.sheetName}".`);
    }
    const headers = sheet.values[headerRowNumber - 1] || [];
    const areaIndexes = headers.flatMap((header, index) =>
      areaAliases.has(normalizeHeader(header)) ? [index] : []
    );
    if (areaIndexes.length !== 1) {
      throw new Error(
        `"${sheet.sheetName}" must have exactly one AREA ASSIGNMENT/SECTION column.`,
      );
    }
    const empCodeIndexes = headers.flatMap((header, index) =>
      empCodeAliases.has(normalizeHeader(header)) ? [index] : []
    );
    if (empCodeIndexes.length !== 1) {
      throw new Error(
        `"${sheet.sheetName}" must have exactly one EMPCODE column to calculate ACTIVE counts.`,
      );
    }

    for (let rowIndex = headerRowNumber; rowIndex < sheet.values.length; rowIndex += 1) {
      const row = sheet.values[rowIndex] || [];
      const section = String(row[areaIndexes[0]] ?? "").trim();
      const sectionKey = normalizeHeader(section);
      if (!sectionKey) continue;
      const employeeKey = String(row[empCodeIndexes[0]] ?? "")
        .trim()
        .toUpperCase();
      if (!employeeKey) continue;
      if (!employeesBySection.has(sectionKey)) {
        employeesBySection.set(sectionKey, {
          section,
          employees: new Set(),
        });
      }
      const sectionEmployees = employeesBySection.get(sectionKey);
      sectionEmployees.employees.add(employeeKey);
    }
  });
  return new Map(
    [...employeesBySection].map(([key, { section, employees }]) => [
      key,
      {
        section,
        required: employees.size,
        active: employees.size,
      },
    ]),
  );
}

function isManningSpecialSection(section) {
  const sectionKey = normalizeHeader(section);
  return MANNING_SPECIAL_SECTION_KEYS.has(sectionKey) ||
    state.manningSpecialCountsBySection.has(sectionKey);
}

function areManningSummaryCountsLoaded(section) {
  return isManningSpecialSection(section)
    ? state.manningSpecialCountsLoaded
    : state.manningRequirementsLoaded;
}

async function loadManningSpecialAttendanceCounts(loadToken, payload) {
  state.manningSpecialCountsLoaded = false;
  state.manningSpecialCountsError = "";
  const sheetData =
    payload?.sheets?.[MANNING_SECTION_SUMMARY_SPECIAL_SHEET];
  if (!sheetData || !Array.isArray(sheetData.values)) {
    throw new Error(
      `No data was returned for "${MANNING_SECTION_SUMMARY_SPECIAL_SHEET}".`,
    );
  }
  if (loadToken !== state.manningSummaryLoadToken) return false;
  const sectionCounts =
    getManningSpecialAttendanceCounts([{
      sheetName: MANNING_SECTION_SUMMARY_SPECIAL_SHEET,
      values: sheetData.values,
    }]);
  if (!sectionCounts.size) {
    state.manningSpecialCountsError =
      `No employees with EMPCODE and AREA ASSIGNMENT/SECTION values were found in "${MANNING_SECTION_SUMMARY_SPECIAL_SHEET}".`;
  }
  state.manningSpecialCountsBySection = sectionCounts;
  state.manningSpecialCountsLoaded = true;
  return true;
}

function renderManningSectionSummary() {
  els.manningSectionSummaryNotice.textContent = "";
  els.manningSectionSummaryNotice.classList.add("hidden");
  els.manningSectionSummaryHead.replaceChildren();
  els.manningSectionSummaryBody.replaceChildren();
  els.manningSectionSummarySpecialHead.replaceChildren();
  els.manningSectionSummarySpecialBody.replaceChildren();
  els.manningSectionSummaryTableView.classList.add("hidden");
  els.manningSectionSummaryChartView.classList.remove("hidden");
  els.manningSectionSummaryChartButton.textContent = "SHOW TABLE";
  els.manningSectionSummaryChartButton.setAttribute("aria-pressed", "true");

  const requirementsBySection = state.manningRequirementsBySection;
  const rows = [...requirementsBySection.values()]
    .filter(({ section }) => !isManningSpecialSection(section))
    .sort((first, second) => first.section.localeCompare(second.section))
    .map(({ section, count, active }) => [
      section,
      "",
      "",
      "",
      String(count),
      String(active),
      "",
    ]);
  [...state.manningSpecialCountsBySection.values()]
    .sort((first, second) => first.section.localeCompare(second.section))
    .forEach((sectionCounts) => {
      if (!state.manningSpecialCountsLoaded) return;
      rows.push([
        sectionCounts.section,
        "",
        "",
        "",
        String(sectionCounts.required),
        String(sectionCounts.active),
        "",
      ]);
    });
  const savedEdits = state.manningSummaryEdits;
  rows.forEach((row) => {
    const saved = savedEdits[normalizeHeader(row[0])];
    if (!saved || typeof saved !== "object") return;
    [1, 2, 3, 4, 6].forEach((fieldIndex) => {
      if (typeof saved[fieldIndex] === "string") row[fieldIndex] = saved[fieldIndex];
    });
  });

  const appendCell = (row, value, isHeader = false) => {
    const cell = document.createElement(isHeader ? "th" : "td");
    if (isHeader) cell.scope = "col";
    cell.textContent = String(value);
    row.appendChild(cell);
    return cell;
  };
  const getRequirementStatus = (item) => {
    if (!areManningSummaryCountsLoaded(item[0])) {
      return { lacking: 0, status: "PENDING" };
    }
    const hasRequiredCount = String(item[4] ?? "").trim() !== "";
    const required = getManningSummaryClientRequired(item);
    const lacking = Math.max(
      0,
      required - Number(item[5] || 0),
    );
    return {
      lacking,
      status: !hasRequiredCount
        ? "PENDING"
        : lacking === 0
        ? "COMPLETE"
        : "INCOMPLETE",
    };
  };
  const getStatusLabel = (status) =>
    status === "COMPLETE"
        ? "ACTIVE"
        : status === "INCOMPLETE"
        ? "VACANT"
        : status;
  const header = document.createElement("tr");
  [
    "SECTION",
    "ASSIGNED COORDINATOR",
    "TRAINING COOR",
    "SEASONAL FROM CLIENT REQ",
    "CLIENT REQ",
    "ACTIVE",
    "LACKING",
    "STATUS",
    "REMARKS",
  ].forEach((label) => appendCell(header, label, true));
  els.manningSectionSummaryHead.appendChild(header.cloneNode(true));
  els.manningSectionSummarySpecialHead.appendChild(header);

  const mainRows = rows.filter((item) => !isManningSpecialSection(item[0]));
  const specialRows = rows.filter((item) => isManningSpecialSection(item[0]));
  const createTotalRow = (label) => {
    const row = document.createElement("tr");
    row.className = "manning-section-summary-total-row";
    appendCell(row, label);
    [1, 2, 3].forEach(() => appendCell(row, ""));
    const clientReqCell = appendCell(row, "0");
    const activeCell = appendCell(row, "0");
    const lackingCell = appendCell(row, "0");
    [7, 8].forEach(() => appendCell(row, ""));
    return { row, clientReqCell, activeCell, lackingCell };
  };
  const mainTotals = createTotalRow("TOTAL MAIN SECTIONS");
  const specialTotals = createTotalRow("TOTAL SPECIAL SECTIONS");
  const totalForField = (items, fieldIndex) =>
    items.reduce((total, item) => {
      const value = Number(String(item[fieldIndex] ?? "").replace(/,/g, ""));
      return total + (Number.isFinite(value) ? value : 0);
    }, 0);
  const updateTotals = () => {
    const formatTotal = (value) => new Intl.NumberFormat("en-US", {
      maximumFractionDigits: 2,
    }).format(value);
    const updateGroupTotals = (totals, items, countsLoaded) => {
      totals.clientReqCell.textContent = countsLoaded
        ? formatTotal(totalForField(items, 4))
        : "—";
      totals.activeCell.textContent = countsLoaded
        ? formatTotal(totalForField(items, 5))
        : "—";
      totals.lackingCell.textContent = countsLoaded
        ? formatTotal(
          items.reduce(
            (total, item) => total + getRequirementStatus(item).lacking,
            0,
          ),
        )
        : "—";
    };
    updateGroupTotals(mainTotals, mainRows, state.manningRequirementsLoaded);
    updateGroupTotals(
      specialTotals,
      specialRows,
      state.manningSpecialCountsLoaded,
    );
  };
  const collectEdits = () => {
    const edits = { ...state.manningSummaryEdits };
    rows.forEach((item) => {
      const sectionKey = normalizeHeader(item[0]);
      edits[sectionKey] = {
        ...(edits[sectionKey] && typeof edits[sectionKey] === "object"
          ? edits[sectionKey]
          : {}),
        1: item[1],
        2: item[2],
        3: item[3],
        6: item[6],
      };
    });
    return edits;
  };
  const saveDraft = () => {
    const edits = collectEdits();
    state.manningSummaryEdits = edits;
    state.manningSummarySaveVersion += 1;
    const error = saveLocalManningSummaryEdits(edits, true);
    if (error) {
      els.manningSectionSummaryNotice.textContent =
        "Could not save this edit on the device.";
      els.manningSectionSummaryNotice.classList.remove("hidden");
    }
  };
  const save = () => {
    try {
      const edits = collectEdits();
      state.manningSummaryEdits = edits;
      saveManningSummaryEdits(edits);
    } catch (error) {
      console.error("Could not prepare shared Manning summary edits:", error);
      els.manningSectionSummaryNotice.textContent =
        "Could not prepare the shared summary edits.";
      els.manningSectionSummaryNotice.classList.remove("hidden");
    }
  };
  const rowsForTables = [
    ...rows.filter((item) => !isManningSpecialSection(item[0])),
    ...rows.filter((item) => isManningSpecialSection(item[0])).sort(
      (first, second) => first[0].localeCompare(second[0]),
    ),
  ];
  rowsForTables.forEach((item) => {
    const row = document.createElement("tr");
    const isSpecialSection = isManningSpecialSection(item[0]);
    const rowBody = isSpecialSection
      ? els.manningSectionSummarySpecialBody
      : els.manningSectionSummaryBody;
    appendCell(row, item[0]);
    [1, 2, 3, 4].forEach((fieldIndex) => {
      const cell = document.createElement("td");
      const input = document.createElement("input");
      input.type = fieldIndex >= 3 ? "number" : "text";
      input.min = "0";
      input.step = fieldIndex === 4 ? "1" : "any";
      input.value = String(item[fieldIndex] ?? "");
      if (fieldIndex === 4) {
        input.title = isSpecialSection
          ? "Edit to override the count fetched from Attendance."
          : "Edit to override the count fetched from MANNING.";
      }
      if (input.type === "text") input.value = input.value.toUpperCase();
      const updateInputValue = (saveDraftChanges = true) => {
        if (input.type === "text") input.value = input.value.toUpperCase();
        item[fieldIndex] = input.value;
        if (fieldIndex === 4) {
          const sectionKey = normalizeHeader(item[0]);
          const edits = { ...state.manningSummaryEdits };
          const sectionEdits = {
            ...(edits[sectionKey] && typeof edits[sectionKey] === "object"
              ? edits[sectionKey]
              : {}),
          };
          if (input.value.trim()) {
            sectionEdits[4] = input.value;
          } else {
            delete sectionEdits[4];
          }
          if (Object.keys(sectionEdits).length) {
            edits[sectionKey] = sectionEdits;
          } else {
            delete edits[sectionKey];
          }
          state.manningSummaryEdits = edits;
        }
        const { lacking, status } = getRequirementStatus(item);
        row.children[6].textContent = String(lacking);
        row.children[7].textContent = getStatusLabel(status);
        row.children[7].className = status === "COMPLETE"
          ? "manning-section-summary-completed"
          : "manning-section-summary-pending";
        updateTotals();
        renderManningSectionSummaryChart(rows);
        if (saveDraftChanges) saveDraft();
      };
      input.addEventListener("input", () => updateInputValue());
      input.addEventListener("change", () => {
        updateInputValue(false);
        save();
      });
      cell.appendChild(input);
      row.appendChild(cell);
    });
    appendCell(row, item[5]);
    const { lacking, status } = getRequirementStatus(item);
    appendCell(
      row,
      areManningSummaryCountsLoaded(item[0]) ? lacking : "—",
    );
    const statusCell = appendCell(row, getStatusLabel(status));
    statusCell.className = status === "COMPLETE"
      ? "manning-section-summary-completed"
      : "manning-section-summary-pending";
    const relieverCell = document.createElement("td");
    const reliever = document.createElement("input");
    reliever.type = "text";
    reliever.value = String(item[6] ?? "").toUpperCase();
    reliever.addEventListener("input", () => {
      reliever.value = reliever.value.toUpperCase();
      item[6] = reliever.value;
      saveDraft();
    });
    reliever.addEventListener("change", save);
    relieverCell.appendChild(reliever);
    row.appendChild(relieverCell);
    rowBody.appendChild(row);
  });
  updateTotals();
  els.manningSectionSummaryBody.appendChild(mainTotals.row);
  els.manningSectionSummarySpecialBody.appendChild(specialTotals.row);
  renderManningSectionSummaryChart(rows);
  if (!state.manningRequirementsLoaded) {
    const existingNotice = els.manningSectionSummaryNotice.textContent.trim();
    const requirementNotice = state.manningRequirementsError ||
      "CLIENT REQ and ACTIVE counts are unavailable until all assigned MANNING tabs load.";
    els.manningSectionSummaryNotice.textContent = [
      existingNotice,
      requirementNotice,
    ].filter(Boolean).join(" ");
    els.manningSectionSummaryNotice.classList.remove("hidden");
  }
}

function getManningSummaryClientRequired(item) {
  const required = Number(String(item[4] ?? "").replace(/,/g, ""));
  return Number.isFinite(required) ? required : 0;
}

function renderManningSectionSummaryChart(rows) {
  const svgNamespace = "http://www.w3.org/2000/svg";
  const getNumber = (value) => {
    const number = Number(String(value ?? "").replace(/,/g, ""));
    return Number.isFinite(number) ? number : 0;
  };
  const metrics = rows.map((item) => {
    const countsLoaded = areManningSummaryCountsLoaded(item[0]);
    const required = getManningSummaryClientRequired(item);
    const active = getNumber(item[5]);
    return {
      section: String(item[0]),
      seasonal: getNumber(item[3]),
      client: getNumber(item[4]),
      required: countsLoaded ? required : 0,
      active: countsLoaded ? active : 0,
      lacking: Math.max(0, required - active),
      status: !countsLoaded
        ? "PENDING"
        : !String(item[4] ?? "").trim()
        ? "PENDING"
        : required <= active
        ? "COMPLETE"
        : "INCOMPLETE",
    };
  });
  const mainMetrics = metrics.filter((item) =>
    !isManningSpecialSection(item.section)
  );
  const specialMetrics = metrics.filter((item) =>
    isManningSpecialSection(item.section)
  ).sort((first, second) => first.section.localeCompare(second.section));
  const format = (value) => new Intl.NumberFormat("en-US", {
    maximumFractionDigits: 2,
  }).format(value);
  const allCountsLoaded = state.manningRequirementsLoaded &&
    state.manningSpecialCountsLoaded;
  els.manningSummaryTotalRequired.textContent = allCountsLoaded
    ? format(mainMetrics.reduce((total, item) => total + item.required, 0))
    : "—";
  els.manningSummaryTotalActive.textContent = allCountsLoaded
    ? format(mainMetrics.reduce((total, item) => total + item.active, 0))
    : "—";
  els.manningSummarySpecialTotalRequired.textContent =
    state.manningSpecialCountsLoaded
      ? format(specialMetrics.reduce((total, item) => total + item.required, 0))
      : "—";
  els.manningSummarySpecialTotalActive.textContent =
    state.manningSpecialCountsLoaded
      ? format(specialMetrics.reduce((total, item) => total + item.active, 0))
      : "—";

  const renderBarChart = (chartMetrics, container, ariaLabel, minChartWidth) => {
    const largestValue = Math.max(
      1,
      ...chartMetrics.flatMap(({ required, active }) => [required, active]),
    );
    const maxValue = Math.max(10, Math.ceil(largestValue / 10) * 10);
    const chartWidth = Math.max(
      minChartWidth,
      chartMetrics.length * 36 + 80,
    );
    const left = 48;
    const right = 28;
    const top = 36;
    const plotHeight = 175;
    const bottom = 110;
    const chartHeight = top + plotHeight + bottom;
    const plotWidth = chartWidth - left - right;
    const groupWidth = plotWidth / Math.max(chartMetrics.length, 1);
    const barWidth = Math.min(18, groupWidth * 0.3);
    const barDepth = 6;
    const pairGap = 5;
    const barSvg = document.createElementNS(svgNamespace, "svg");
    barSvg.classList.add("manning-summary-bar-svg");
    barSvg.setAttribute("viewBox", `0 0 ${chartWidth} ${chartHeight}`);
    barSvg.setAttribute("role", "img");
    barSvg.setAttribute("aria-label", ariaLabel);
    const addBarElement = (tagName, attributes, text = "") => {
      const element = document.createElementNS(svgNamespace, tagName);
      Object.entries(attributes).forEach(([name, value]) =>
        element.setAttribute(name, String(value))
      );
      if (text) element.textContent = text;
      barSvg.appendChild(element);
      return element;
    };
    addBarElement("text", {
      x: left,
      y: 16,
      class: "bar-heading",
    }, "EMPLOYEE COUNT");
    for (let tick = 0; tick <= 4; tick += 1) {
      const value = (maxValue / 4) * tick;
      const y = top + plotHeight - (plotHeight / 4) * tick;
      addBarElement("line", {
        x1: left,
        y1: y,
        x2: chartWidth - right,
        y2: y,
        class: "bar-grid-line",
      });
      addBarElement("text", {
        x: left - 8,
        y: y + 3,
        "text-anchor": "end",
        class: "bar-axis-label",
      }, format(value));
    }
    chartMetrics.forEach(({ section, required, active }, index) => {
      const centerX = left + groupWidth * (index + 0.5);
      const pairWidth = barWidth * 2 + pairGap;
      const baseY = top + plotHeight;
      [
        { label: "Required", value: required, className: "required" },
        { label: "Active", value: active, className: "active" },
      ].forEach((bar, seriesIndex) => {
        const x = centerX - pairWidth / 2 +
          seriesIndex * (barWidth + pairGap);
        const barHeight = (bar.value / maxValue) * plotHeight;
        const y = baseY - barHeight;
        if (barHeight > 0) {
          addBarElement("path", {
            d: `M ${x + barWidth} ${y} L ${x + barWidth + barDepth} ${y - barDepth} L ${x + barWidth + barDepth} ${baseY - barDepth} L ${x + barWidth} ${baseY} Z`,
            class: `bar-side ${bar.className}`,
          });
          addBarElement("path", {
            d: `M ${x} ${y} L ${x + barDepth} ${y - barDepth} L ${x + barWidth + barDepth} ${y - barDepth} L ${x + barWidth} ${y} Z`,
            class: `bar-top ${bar.className}`,
          });
          const rect = addBarElement("rect", {
            x,
            y,
            width: barWidth,
            height: barHeight,
            class: `bar-fill ${bar.className}`,
          });
          const title = document.createElementNS(svgNamespace, "title");
          title.textContent = `${section} - ${bar.label}: ${format(bar.value)}`;
          rect.appendChild(title);
        }
        addBarElement("text", {
          x: x + (barWidth + barDepth) / 2,
          y: Math.max(barHeight ? y - 5 : baseY - 5, top - 4),
          "text-anchor": "middle",
          class: "bar-value",
        }, format(bar.value));
      });
      const labelX = centerX + groupWidth * 0.36;
      const labelY = baseY + 18;
      addBarElement("text", {
        x: labelX,
        y: labelY,
        transform: `rotate(-52 ${labelX} ${labelY})`,
        "text-anchor": "end",
        class: "bar-section-label",
      }, section);
    });
    container.replaceChildren(barSvg);
  };
  renderBarChart(
    mainMetrics,
    els.manningSummaryBarChart,
    "Required and active staffing by main section",
    540,
  );
  renderBarChart(
    specialMetrics,
    els.manningSummarySpecialBarChart,
    "Required and active staffing by special section",
    420,
  );

  const statusColors = new Map([
    ["ACTIVE", "#1d9a72"],
    ["VACANT", "#f07836"],
  ]);
  const renderStatusPie = (groupMetrics, chart, legend, label) => {
    const activeCount = groupMetrics.reduce(
      (total, item) => total + item.active,
      0,
    );
    const vacantCount = groupMetrics.reduce(
      (total, item) => total + item.lacking,
      0,
    );
    render3dPieChart(
      chart,
      legend,
      [
        { label: "ACTIVE", value: activeCount },
        { label: "VACANT", value: vacantCount },
      ],
      statusColors,
      "NO STAFFING DATA",
      label,
      (sliceLabel, value) => `TOTAL ${sliceLabel}: ${format(value)}`,
    );
  };
  renderStatusPie(
    mainMetrics,
    els.manningSummaryPieChart,
    els.manningSummaryPieLegend,
    "Three-dimensional section status chart for main sections",
  );
  renderStatusPie(
    specialMetrics,
    els.manningSummarySpecialPieChart,
    els.manningSummarySpecialPieLegend,
    "Three-dimensional section status chart for special sections",
  );

  const columns = ["seasonal", "client", "active", "lacking"];
  const renderHeatmap = (groupMetrics, container) => {
    const heatmap = document.createElement("table");
    heatmap.className = "manning-summary-heatmap-table";
    const heatmapHead = document.createElement("thead");
    const headingRow = document.createElement("tr");
    ["SECTION", "SEASONAL", "CLIENT REQ", "ACTIVE", "LACKING"].forEach((label) => {
      const cell = document.createElement("th");
      cell.scope = "col";
      cell.textContent = label;
      headingRow.appendChild(cell);
    });
    heatmapHead.appendChild(headingRow);
    heatmap.appendChild(heatmapHead);
    const heatmapBody = document.createElement("tbody");
    const columnMaxima = columns.map((key) =>
      Math.max(1, ...groupMetrics.map((item) => Math.abs(item[key])))
    );
    groupMetrics.forEach((item) => {
      const row = document.createElement("tr");
      const sectionCell = document.createElement("th");
      sectionCell.scope = "row";
      sectionCell.textContent = item.section;
      row.appendChild(sectionCell);
      columns.forEach((key, index) => {
        const value = item[key];
        const intensity = Math.abs(value) / columnMaxima[index];
        const cell = document.createElement("td");
        cell.textContent = format(value);
        if (key === "lacking") {
          const color = value > 0
            ? [240, 120, 54]
            : value < 0
            ? [59, 111, 196]
            : [29, 154, 114];
          cell.style.backgroundColor =
            `rgba(${color.join(",")},${0.1 + intensity * 0.48})`;
        } else {
          cell.style.backgroundColor =
            `rgba(59,111,196,${0.08 + intensity * 0.42})`;
        }
        row.appendChild(cell);
      });
      heatmapBody.appendChild(row);
    });
    heatmap.appendChild(heatmapBody);
    container.replaceChildren(heatmap);
  };
  renderHeatmap(mainMetrics, els.manningSummaryHeatmap);
  renderHeatmap(specialMetrics, els.manningSummarySpecialHeatmap);
}

function getManningSummaryLocalStorageKey() {
  return `manning-summary-shared:${state.profile?.username || "user"}`;
}

function readLocalManningSummaryEdits() {
  const edits = {};
  let unsynced = false;
  const merge = (value) => {
    let parsed = value;
    if (!parsed || typeof parsed !== "object" || Array.isArray(parsed)) return;
    if (
      parsed.summary && typeof parsed.summary === "object" &&
      !Array.isArray(parsed.summary)
    ) {
      unsynced = parsed.unsynced === true;
      parsed = parsed.summary;
    }
    Object.entries(parsed).forEach(([section, rawFields]) => {
      if (
        normalizeHeader(section) !== section || !rawFields ||
        typeof rawFields !== "object" || Array.isArray(rawFields)
      ) {
        return;
      }
      const fields = {};
      Object.entries(rawFields).forEach(([field, value]) => {
        if (["1", "2", "3", "4", "6"].includes(field) && typeof value === "string") {
          fields[field] = value;
        }
      });
      edits[section] = { ...edits[section], ...fields };
    });
  };
  let localError = null;
  try {
    const username = state.profile?.username || "user";
    const legacyPrefix = `manning-summary:${username}:`;
    const legacyKeys = [];
    for (let index = 0; index < localStorage.length; index += 1) {
      const key = localStorage.key(index);
      if (key?.startsWith(legacyPrefix)) legacyKeys.push(key);
    }
    const currentKey =
      `${legacyPrefix}${state.spreadsheetId || "sheet"}:${state.sheetName || ""}`;
    legacyKeys.sort((first, second) =>
      first === currentKey ? 1 : second === currentKey ? -1 : 0
    );
    legacyKeys.forEach((key) => {
      const saved = localStorage.getItem(key);
      if (!saved) return;
      try {
        merge(JSON.parse(saved));
      } catch (error) {
        console.warn("Could not read a previous Manning summary cache:", error);
      }
    });
    const shared = localStorage.getItem(getManningSummaryLocalStorageKey());
    if (shared) {
      try {
        merge(JSON.parse(shared));
      } catch (error) {
        console.warn("Could not read the shared Manning summary cache:", error);
      }
    }
  } catch (error) {
    console.error("Could not read Manning summary data from this device:", error);
    localError = error;
  }
  return {
    edits: Object.keys(edits).length ? edits : null,
    unsynced,
    localError,
  };
}

function saveLocalManningSummaryEdits(edits, unsynced) {
  try {
    localStorage.setItem(
      getManningSummaryLocalStorageKey(),
      JSON.stringify({
        summary: edits,
        updatedAt: new Date().toISOString(),
        unsynced,
      }),
    );
    return null;
  } catch (error) {
    console.error("Could not save Manning summary data on this device:", error);
    return error;
  }
}

function saveManningSummaryEdits(edits) {
  const version = ++state.manningSummarySaveVersion;
  const localError = saveLocalManningSummaryEdits(edits, true);
  state.manningSummarySaveCount += 1;
  state.manningSummarySaveQueue = state.manningSummarySaveQueue
    .catch(() => {})
    .then(async () => {
      try {
        await api("manningSummarySave", { summary: edits });
        if (version === state.manningSummarySaveVersion) {
          const cacheError = saveLocalManningSummaryEdits(edits, false);
          els.manningSectionSummaryNotice.textContent = cacheError
            ? "Shared summary saved, but this device could not cache it."
            : "Shared summary saved.";
          els.manningSectionSummaryNotice.classList.remove("hidden");
        }
      } catch (error) {
        console.error("Could not save shared Manning summary:", error);
        if (version === state.manningSummarySaveVersion) {
          els.manningSectionSummaryNotice.textContent = localError
            ? `Could not save on this device or sync to the cloud. ${error.message || ""}`.trim()
            : `Saved on this device only; cloud sync failed. ${error.message || ""}`.trim();
          els.manningSectionSummaryNotice.classList.remove("hidden");
        }
      } finally {
        state.manningSummarySaveCount -= 1;
        applyPendingAppUpdate();
      }
    });
}

async function openManningSectionSummaryPage() {
  const loadToken = ++state.manningSummaryLoadToken;
  state.manningRequirementsLoaded = false;
  state.manningRequirementsError = "";
  state.manningRequirementsBySection = new Map();
  state.manningSpecialCountsLoaded = false;
  state.manningSpecialCountsError = "";
  state.manningSpecialCountsBySection = new Map();
  state.manningSectionSummaryOpen = true;
  document.body.classList.add("manning-summary-open");
  els.manningDashboardView.classList.add("hidden");
  els.comingSoonView.classList.add("hidden");
  els.manningSectionSummaryPage.classList.remove("hidden");
  els.manningSectionSummaryNotice.textContent = "Loading shared summary...";
  els.manningSectionSummaryNotice.classList.remove("hidden");
  els.manningSectionSummaryTableView.classList.add("hidden");
  els.manningSectionSummaryChartView.classList.add("hidden");
  els.manningSectionSummaryChartButton.disabled = true;
  const localSummary = readLocalManningSummaryEdits();
  let sharedLoadNotice = "";
  let sharedLoaded = false;
  try {
    const result = await api("manningSummaryLoad");
    if (loadToken !== state.manningSummaryLoadToken) return;
    const saved = result?.summary;
    const serverEdits = saved && typeof saved === "object" &&
        !Array.isArray(saved)
      ? saved
      : {};
    if (localSummary.unsynced && localSummary.edits) {
      state.manningSummaryEdits = localSummary.edits;
      await api("manningSummarySave", {
        summary: state.manningSummaryEdits,
      });
    } else if (Object.keys(serverEdits).length) {
      state.manningSummaryEdits = serverEdits;
    } else if (localSummary.edits) {
      state.manningSummaryEdits = localSummary.edits;
      await api("manningSummarySave", {
        summary: state.manningSummaryEdits,
      });
    } else {
      state.manningSummaryEdits = {};
    }
    if (loadToken !== state.manningSummaryLoadToken) return;
    sharedLoaded = true;
  } catch (error) {
    console.error("Could not load shared Manning summary:", error);
    if (loadToken !== state.manningSummaryLoadToken) return;
    state.manningSummaryEdits = localSummary.edits || {};
    const localStatus = localSummary.edits
      ? "Showing this device's saved data."
      : localSummary.localError
      ? "This device's storage is unavailable."
      : "You can edit; changes will be saved on this device.";
    sharedLoadNotice =
      `${localStatus} Cloud sync unavailable. ${error.message || ""}`.trim();
    if (localSummary.localError) {
      sharedLoadNotice += " Local storage could not be read.";
    }
  }
  if (loadToken !== state.manningSummaryLoadToken) return;
  els.manningSectionSummaryNotice.textContent =
    "Loading CONSOLIDATED and Special Sections counts...";
  els.manningSectionSummaryNotice.classList.remove("hidden");
  try {
    const summarySource = await loadManningSectionSummarySource(loadToken);
    if (!summarySource || loadToken !== state.manningSummaryLoadToken) return;
    const [mainCountsLoad, specialCountsLoad] = await Promise.allSettled([
      loadManningSectionCounts(
        summarySource.source,
        summarySource.payload,
      ),
      loadManningSpecialAttendanceCounts(
        loadToken,
        summarySource.payload,
      ),
    ]);
    if (mainCountsLoad.status === "rejected") {
      console.error(
        "Could not calculate main section counts from CONSOLIDATED:",
        mainCountsLoad.reason,
      );
      state.manningRequirementsError =
        mainCountsLoad.reason instanceof Error
          ? mainCountsLoad.reason.message
          : String(mainCountsLoad.reason);
    }
    if (specialCountsLoad.status === "rejected") {
      console.error(
        "Could not calculate Special Sections counts:",
        specialCountsLoad.reason,
      );
      state.manningSpecialCountsError =
        specialCountsLoad.reason instanceof Error
          ? specialCountsLoad.reason.message
          : String(specialCountsLoad.reason);
    }
  } catch (error) {
    console.error("Could not load Manning section summary data:", error);
    const message = error instanceof Error ? error.message : String(error);
    state.manningRequirementsError = message;
    state.manningSpecialCountsError = message;
  } finally {
    if (loadToken === state.manningSummaryLoadToken) {
      const cacheError = saveLocalManningSummaryEdits(
        state.manningSummaryEdits,
        !sharedLoaded,
      );
      renderManningSectionSummary();
      const specialCountsErrorAlreadyShown =
        state.manningSpecialCountsError &&
        state.manningSpecialCountsError === state.manningRequirementsError;
      const notices = [
        sharedLoadNotice,
        specialCountsErrorAlreadyShown
          ? ""
          : state.manningSpecialCountsError
          ? `${state.manningSpecialCountsLoaded ? "Special section data warning." : "Special section counts are unavailable."} ${state.manningSpecialCountsError}`
          : "",
        cacheError
          ? sharedLoaded
            ? "Shared data loaded, but this device could not cache it."
            : "This device could not cache the pending summary data."
          : "",
      ].filter(Boolean);
      if (notices.length) {
        els.manningSectionSummaryNotice.textContent = [
          els.manningSectionSummaryNotice.textContent,
          ...notices,
        ].filter(Boolean).join(" ");
        els.manningSectionSummaryNotice.classList.remove("hidden");
      }
      els.manningSectionSummaryChartButton.disabled = false;
    }
  }
}

function closeManningSectionSummaryPage() {
  state.manningSectionSummaryOpen = false;
  state.manningSummaryLoadToken += 1;
  document.body.classList.remove("manning-summary-open");
  els.manningSectionSummaryPage.classList.add("hidden");
  if (isDataDashboard(state.activeDashboard)) {
    els.manningDashboardView.classList.remove("hidden");
  } else {
    els.comingSoonView.classList.remove("hidden");
  }
  applyPendingAppUpdate();
}

function renderTardinessSummary(rows) {
  state.tardinessSummaryRows = rows;
  if (isAbsentMonitoringDashboard()) {
    renderFetchedAbsentAttendanceSummary(rows);
    return;
  }
  els.tardinessAreaDetailSection.classList.remove("hidden");
  els.tardinessAreaDetailTitle.textContent = "DETAILS BY AREA";
  els.tardinessAreaFilterControl.classList.remove("hidden");
  els.tardinessOccurrenceFilterControl.classList.remove("hidden");
  els.absentEntryFilterByControl.classList.add("hidden");
  els.absentEntryFilterValueControl.classList.add("hidden");
  const monitoringLabel = getMonitoringLabel();
  els.tardinessSummaryDialogTitle.textContent =
    `${monitoringLabel.toUpperCase()} MONITORING SUMMARY`;
  els.tardinessSummaryDialog.querySelector(".summary-report-panel")
    .setAttribute(
      "aria-label",
      `${monitoringLabel} summary by area and late range`,
    );
  els.tardinessSummaryHead.replaceChildren();
  els.tardinessSummaryBody.replaceChildren();
  els.tardinessAreaDetailBody.replaceChildren();
  els.tardinessSummaryNotice.textContent = "";
  els.tardinessSummaryNotice.classList.add("hidden");

  const areaIndex = getTardinessColumnIndex([
    "SECTION BLDG",
    "SECTION/BLDG",
    "AREA ASSIGNMENT/SECTION",
    "AREA",
  ]);
  const lateRangeIndex = getTardinessColumnIndex(["LATE RANGE"]);
  if (areaIndex < 0 || lateRangeIndex < 0) {
    els.tardinessSummaryNotice.textContent =
      "The summary needs unique SECTION BLDG and LATE RANGE columns.";
    els.tardinessSummaryNotice.classList.remove("hidden");
    els.tardinessAreaFilter.replaceChildren(new Option("ALL AREAS", "__ALL__"));
    els.tardinessAreaDetailNotice.textContent =
      "Area details cannot load without a unique area column.";
    els.tardinessAreaDetailNotice.classList.remove("hidden");
    return;
  }

  const ranges = TARDINESS_SUMMARY_RANGES;
  const rangeIndexes = new Map(
    ranges.map((range, index) => [normalizeHeader(range), index]),
  );
  const groups = new Map();
  rows.forEach((row) => {
    const area = String(row[areaIndex] ?? "").trim().toUpperCase() || "(NO AREA)";
    if (!groups.has(area)) {
      groups.set(area, new Array(ranges.length).fill(0));
    }
    const rangeIndex = rangeIndexes.get(normalizeHeader(row[lateRangeIndex]));
    if (rangeIndex !== undefined) groups.get(area)[rangeIndex] += 1;
  });
  const areas = [...new Set(rows.map((row) =>
    String(row[areaIndex] ?? "").trim().toUpperCase() || "(NO AREA)"
  ))].sort((a, b) => a.localeCompare(b));
  els.tardinessAreaFilter.replaceChildren(new Option("ALL AREAS", "__ALL__"));
  areas.forEach((area) => els.tardinessAreaFilter.add(new Option(area, area)));
  els.tardinessAreaFilter.value = "__ALL__";
  const occurrenceIndex = getTardinessColumnIndex([
    "OCCURRENCE",
    "OCCURENCE",
    "OCURRENCE",
  ]);
  if (occurrenceIndex >= 0) {
    const occurrences = getMonitoringFilterValues(
      rows,
      occurrenceIndex,
      "OCCURRENCE",
    );
    els.tardinessOccurrenceFilter.replaceChildren(
      new Option("ALL OCCURRENCES", "__ALL__"),
      ...occurrences.map((value) => new Option(value, value)),
    );
  } else {
    els.tardinessOccurrenceFilterControl.classList.add("hidden");
  }
  els.tardinessOccurrenceFilter.value = "__ALL__";
  renderTardinessAreaDetails(rows);

  const headerRow = document.createElement("tr");
  ["AREA", ...ranges, "TOTAL"].forEach((label) => {
    const cell = document.createElement("th");
    cell.scope = "col";
    cell.textContent = label;
    headerRow.appendChild(cell);
  });
  els.tardinessSummaryHead.appendChild(headerRow);

  if (!groups.size) {
    els.tardinessSummaryNotice.textContent =
      `No ${monitoringLabel.toLowerCase()} records to summarize.`;
    els.tardinessSummaryNotice.classList.remove("hidden");
    return;
  }

  const totals = new Array(ranges.length).fill(0);
  groups.forEach((counts, area) => {
    const row = document.createElement("tr");
    const areaCell = document.createElement("td");
    areaCell.textContent = area;
    row.appendChild(areaCell);
    let areaTotal = 0;
    counts.forEach((count, index) => {
      totals[index] += count;
      areaTotal += count;
      const cell = document.createElement("td");
      cell.textContent = String(count);
      row.appendChild(cell);
    });
    const totalCell = document.createElement("td");
    totalCell.textContent = String(areaTotal);
    row.appendChild(totalCell);
    els.tardinessSummaryBody.appendChild(row);
  });

  const totalRow = document.createElement("tr");
  totalRow.className = "summary-report-grand-total tardiness-summary-grand-total";
  const totalLabel = document.createElement("td");
  totalLabel.textContent = "TOTAL";
  totalRow.appendChild(totalLabel);
  let grandTotal = 0;
  totals.forEach((count) => {
    grandTotal += count;
    const cell = document.createElement("td");
    cell.textContent = String(count);
    totalRow.appendChild(cell);
  });
  const grandTotalCell = document.createElement("td");
  grandTotalCell.textContent = String(grandTotal);
  totalRow.appendChild(grandTotalCell);
  els.tardinessSummaryBody.appendChild(totalRow);
}

function renderAbsentMonitoringSummary(rows) {
  els.tardinessSummaryDialogTitle.textContent = "ABSENT MONITORING SUMMARY";
  els.tardinessSummaryDialog.querySelector(".summary-report-panel")
    .setAttribute(
      "aria-label",
      "Absent summary by SECTION-BLDG and TYPE OF LEAVE",
    );
  els.tardinessAreaDetailSection.classList.remove("hidden");
  els.tardinessAreaDetailTitle.textContent = "ABSENT ENTRY LIST";
  els.tardinessAreaFilterControl.classList.add("hidden");
  els.tardinessOccurrenceFilterControl.classList.add("hidden");
  els.absentEntryFilterByControl.classList.remove("hidden");
  els.absentEntryFilterValueControl.classList.remove("hidden");
  els.tardinessSummaryHead.replaceChildren();
  els.tardinessSummaryBody.replaceChildren();
  els.tardinessSummaryNotice.textContent = "";
  els.tardinessSummaryNotice.classList.add("hidden");

  const sectionIndex = getTardinessColumnIndex([
    "SECTION-BLDG",
    "SECTION BLDG",
    "SECTION/BLDG",
  ]);
  const typeIndex = getTardinessColumnIndex(["TYPE OF LEAVE"]);
  if (sectionIndex < 0 || typeIndex < 0) {
    els.tardinessSummaryNotice.textContent =
      "The summary needs unique SECTION-BLDG and TYPE OF LEAVE columns.";
    els.tardinessSummaryNotice.classList.remove("hidden");
    return;
  }
  renderAbsentEntryList(rows);

  const typeOfLeaveSelect = els.tardinessEntryFields.querySelector(
    '[data-monitoring-entry-group="absent"] [data-monitoring-entry-field="typeofleave"]',
  );
  const excludedTypeKey = normalizeHeader("N/A");
  const typeColumns = Array.from(typeOfLeaveSelect.options)
    .filter((option) =>
      option.value && normalizeHeader(option.value) !== excludedTypeKey
    )
    .map((option) => ({
      key: normalizeHeader(option.value),
      label: option.textContent.trim().toUpperCase(),
    }));
  const typeColumnKeys = new Set(typeColumns.map(({ key }) => key));
  rows.forEach((row) => {
    const type = String(row[typeIndex] ?? "").trim();
    const key = normalizeHeader(type);
    if (key && key !== excludedTypeKey && !typeColumnKeys.has(key)) {
      typeColumnKeys.add(key);
      typeColumns.push({ key, label: type.toUpperCase() });
    } else if (!key && !typeColumnKeys.has("__NO_TYPE__")) {
      typeColumnKeys.add("__NO_TYPE__");
      typeColumns.push({ key: "__NO_TYPE__", label: "(NO TYPE OF LEAVE)" });
    }
  });

  const typeColumnIndexes = new Map(
    typeColumns.map(({ key }, index) => [key, index]),
  );
  const groups = new Map();
  const sectionTotals = new Map();
  rows.forEach((row) => {
    const section = String(row[sectionIndex] ?? "").trim().toUpperCase() ||
      "(NO SECTION-BLDG)";
    const type = normalizeHeader(row[typeIndex]) || "__NO_TYPE__";
    const typeColumnIndex = typeColumnIndexes.get(type);
    sectionTotals.set(section, (sectionTotals.get(section) || 0) + 1);
    if (!groups.has(section)) {
      groups.set(section, new Array(typeColumns.length).fill(0));
    }
    if (typeColumnIndex === undefined) return;
    groups.get(section)[typeColumnIndex] += 1;
  });

  const headerRow = document.createElement("tr");
  ["SECTION-BLDG", ...typeColumns.map(({ label }) => label), "TOTAL"]
    .forEach((label) => {
      const cell = document.createElement("th");
      cell.scope = "col";
      cell.textContent = label;
      headerRow.appendChild(cell);
    });
  els.tardinessSummaryHead.appendChild(headerRow);

  if (!groups.size) {
    els.tardinessSummaryNotice.textContent =
      "No absent records to summarize.";
    els.tardinessSummaryNotice.classList.remove("hidden");
    return;
  }

  const totals = new Array(typeColumns.length).fill(0);
  [...groups.entries()]
    .sort(([first], [second]) => first.localeCompare(second))
    .forEach(([section, counts]) => {
      const row = document.createElement("tr");
      const sectionCell = document.createElement("td");
      sectionCell.textContent = section;
      row.appendChild(sectionCell);
      counts.forEach((count, index) => {
        totals[index] += count;
        const cell = document.createElement("td");
        cell.textContent = String(count);
        row.appendChild(cell);
      });
      const totalCell = document.createElement("td");
      totalCell.textContent = String(sectionTotals.get(section) || 0);
      row.appendChild(totalCell);
      els.tardinessSummaryBody.appendChild(row);
    });

  const totalRow = document.createElement("tr");
  totalRow.className = "summary-report-grand-total tardiness-summary-grand-total";
  const totalLabel = document.createElement("td");
  totalLabel.textContent = "TOTAL";
  totalRow.appendChild(totalLabel);
  totals.forEach((count) => {
    const cell = document.createElement("td");
    cell.textContent = String(count);
    totalRow.appendChild(cell);
  });
  const grandTotalCell = document.createElement("td");
  grandTotalCell.textContent = String(rows.length);
  totalRow.appendChild(grandTotalCell);
  els.tardinessSummaryBody.appendChild(totalRow);
}

function renderFetchedAbsentAttendanceSummary(rows) {
  els.tardinessSummaryDialogTitle.textContent = "ABSENT ATTENDANCE SUMMARY";
  els.tardinessSummaryDialog.querySelector(".summary-report-panel")
    .setAttribute("aria-label", "Absent attendance entries by section");
  els.tardinessAreaDetailSection.classList.remove("hidden");
  els.tardinessAreaDetailTitle.textContent = "ABSENT ATTENDANCE RECORDS";
  els.tardinessAreaFilterControl.classList.add("hidden");
  els.tardinessOccurrenceFilterControl.classList.add("hidden");
  els.absentEntryFilterByControl.classList.add("hidden");
  els.absentEntryFilterValueControl.classList.add("hidden");
  els.tardinessSummaryHead.replaceChildren();
  els.tardinessSummaryBody.replaceChildren();
  els.tardinessSummaryNotice.textContent = "";
  els.tardinessSummaryNotice.classList.add("hidden");
  els.tardinessAreaDetailHead.replaceChildren();
  els.tardinessAreaDetailBody.replaceChildren();
  els.tardinessAreaDetailNotice.textContent = "";
  els.tardinessAreaDetailNotice.classList.add("hidden");

  const sectionIndex = getTardinessColumnIndex([
    "SECTION-BLDG",
    "SECTION BLDG",
    "SECTION/BLDG",
  ]);
  if (sectionIndex < 0) {
    els.tardinessSummaryNotice.textContent =
      "The Absent summary needs the Attendance section column.";
    els.tardinessSummaryNotice.classList.remove("hidden");
    return;
  }
  const totalsBySection = new Map();
  rows.forEach((row) => {
    const section = String(row[sectionIndex] ?? "").trim().toUpperCase() ||
      "(NO SECTION-BLDG)";
    totalsBySection.set(section, (totalsBySection.get(section) || 0) + 1);
  });
  const headerRow = document.createElement("tr");
  ["SECTION-BLDG", "A.STAT = AB"].forEach((label) => {
    const cell = document.createElement("th");
    cell.scope = "col";
    cell.textContent = label;
    headerRow.appendChild(cell);
  });
  els.tardinessSummaryHead.appendChild(headerRow);
  [...totalsBySection.entries()]
    .sort(([first], [second]) => first.localeCompare(second))
    .forEach(([section, count]) => {
      const row = document.createElement("tr");
      const sectionCell = document.createElement("td");
      sectionCell.textContent = section;
      const countCell = document.createElement("td");
      countCell.textContent = String(count);
      row.append(sectionCell, countCell);
      els.tardinessSummaryBody.appendChild(row);
    });
  const totalRow = document.createElement("tr");
  totalRow.className =
    "summary-report-grand-total tardiness-summary-grand-total";
  const totalLabel = document.createElement("td");
  totalLabel.textContent = "TOTAL";
  const totalCount = document.createElement("td");
  totalCount.textContent = String(rows.length);
  totalRow.append(totalLabel, totalCount);
  els.tardinessSummaryBody.appendChild(totalRow);

  const fields = [
    { label: "MONTH", aliases: ["MONTH"] },
    { label: "WEEK", aliases: ["WEEK"] },
    { label: "DATE", aliases: ["DATE"] },
    { label: "EMPCODE", aliases: ["EMPCODE"] },
    { label: "FULL NAME", aliases: ["FULL NAME"] },
    { label: "SECTION-BLDG", aliases: ["SECTION-BLDG"] },
    { label: "POSITION", aliases: ["POSITION"] },
    { label: "OCCURRENCE", aliases: ["OCCURRENCE"] },
  ].map((field) => ({
    ...field,
    index: getTardinessColumnIndex(field.aliases),
  }));
  const detailsHeader = document.createElement("tr");
  fields.forEach(({ label }) => {
    const cell = document.createElement("th");
    cell.scope = "col";
    cell.textContent = label;
    detailsHeader.appendChild(cell);
  });
  els.tardinessAreaDetailHead.appendChild(detailsHeader);
  if (!rows.length) {
    els.tardinessSummaryNotice.textContent =
      "No A.STAT = AB records match the selected date range.";
    els.tardinessSummaryNotice.classList.remove("hidden");
    return;
  }
  rows.forEach((row) => {
    const tableRow = document.createElement("tr");
    fields.forEach((field) => {
      const cell = document.createElement("td");
      const rowIndex = getStateRowIndex(row);
      const rawRow = rowIndex >= 0
        ? state.rawRows[state.rowNumbers[rowIndex] - 1] || []
        : [];
      cell.textContent = formatDashboardCell(
        row[field.index],
        rawRow[field.index],
        field.label,
      );
      tableRow.appendChild(cell);
    });
    els.tardinessAreaDetailBody.appendChild(tableRow);
  });
}

function getMonitoringFilterValues(rows, columnIndex, label) {
  const values = [...new Set(rows.map((row) =>
    String(row[columnIndex] ?? "").trim().toUpperCase() ||
      `(NO ${label})`
  ))];
  return values.sort((first, second) => {
    if (label === "OCCURRENCE") {
      const firstNumber = Number(first);
      const secondNumber = Number(second);
      if (Number.isFinite(firstNumber) && Number.isFinite(secondNumber)) {
        return firstNumber - secondNumber;
      }
      if (Number.isFinite(firstNumber)) return -1;
      if (Number.isFinite(secondNumber)) return 1;
    }
    return first.localeCompare(second);
  });
}

function renderAbsentEntryList(rows) {
  const filterBy = ["sectionbldg", "typeofleave", "occurrence"].includes(
    els.absentEntryFilterBy.value,
  )
    ? els.absentEntryFilterBy.value
    : "sectionbldg";
  const fields = [
    { label: "DATE", aliases: ["DATE"] },
    { label: "EMPCODE", aliases: ["EMPCODE", "EMPLOYEE CODE", "EMP CODE"] },
    {
      label: "FULL NAME",
      aliases: ["FULL NAME", "FULLNAME", "EMPLOYEE NAME", "NAME"],
    },
    { label: "RELIEVERS", aliases: ["RELIEVERS"] },
    { label: "POSITION", aliases: ["POSITION"] },
    {
      label: "SECTION-BLDG",
      aliases: ["SECTION-BLDG", "SECTION BLDG", "SECTION/BLDG"],
    },
    {
      label: "SPECIFIC REASON OF ABSENT",
      aliases: ["SPECIFIC REASON OF ABSENT"],
    },
    { label: "TYPE OF LEAVE", aliases: ["TYPE OF LEAVE"] },
    {
      label: "OCCURRENCE",
      aliases: ["OCCURRENCE", "OCCURENCE", "OCURRENCE"],
    },
  ].map((field) => ({
    ...field,
    index: getTardinessColumnIndex(field.aliases),
  }));
  const missingFields = fields
    .filter((field) => field.index < 0)
    .map((field) => field.label);
  els.tardinessAreaDetailHead.replaceChildren();
  els.tardinessAreaDetailBody.replaceChildren();
  els.tardinessAreaDetailNotice.textContent = "";
  els.tardinessAreaDetailNotice.classList.add("hidden");
  if (missingFields.length) {
    els.tardinessAreaDetailNotice.textContent =
      `The absent entry list needs these columns: ${missingFields.join(", ")}.`;
    els.tardinessAreaDetailNotice.classList.remove("hidden");
    return;
  }

  const filterLabel = filterBy === "sectionbldg"
    ? "SECTION-BLDG"
    : filterBy === "typeofleave"
    ? "TYPE OF LEAVE"
    : "OCCURRENCE";
  const filterField = fields.find((field) => field.label === filterLabel);
  els.absentEntryFilterValueTitle.textContent = filterLabel;
  const filterValues = getMonitoringFilterValues(
    rows,
    filterField.index,
    filterLabel,
  );
  const previousValue = els.absentEntryFilterValue.value;
  els.absentEntryFilterValue.replaceChildren(
    new Option(`ALL ${filterLabel}`, "__ALL__"),
    ...filterValues.map((value) => new Option(value, value)),
  );
  els.absentEntryFilterValue.value = filterValues.includes(previousValue)
    ? previousValue
    : "__ALL__";

  const headerRow = document.createElement("tr");
  fields.forEach(({ label }) => {
    const cell = document.createElement("th");
    cell.scope = "col";
    cell.textContent = label;
    headerRow.appendChild(cell);
  });
  els.tardinessAreaDetailHead.appendChild(headerRow);

  const selectedValue = els.absentEntryFilterValue.value;
  const visibleRows = rows.filter((row) => {
    if (selectedValue === "__ALL__") return true;
    const value = String(row[filterField.index] ?? "").trim().toUpperCase() ||
      `(NO ${filterLabel})`;
    return value === selectedValue;
  });
  if (!visibleRows.length) {
    els.tardinessAreaDetailNotice.textContent =
      "No absent entries match this filter.";
    els.tardinessAreaDetailNotice.classList.remove("hidden");
    return;
  }

  visibleRows.forEach((row) => {
    const tableRow = document.createElement("tr");
    const rowIndex = getStateRowIndex(row);
    const rawRow = rowIndex >= 0
      ? state.rawRows[state.rowNumbers[rowIndex] - 1] || []
      : [];
    fields.forEach((field) => {
      const cell = document.createElement("td");
      cell.textContent = formatDashboardCell(
        row[field.index],
        rawRow[field.index],
        field.label,
      );
      tableRow.appendChild(cell);
    });
    els.tardinessAreaDetailBody.appendChild(tableRow);
  });
}

function renderTardinessAreaDetails(rows) {
  const fields = [
    { label: "DATE", aliases: ["DATE"] },
    { label: "EMPCODE", aliases: ["EMPCODE", "EMPLOYEE CODE", "EMP CODE"] },
    {
      label: "FULLNAME",
      aliases: ["FULLNAME", "FULL NAME", "EMPLOYEE NAME", "NAME"],
    },
    {
      label: "SECTION BLDG",
      aliases: ["SECTION BLDG", "SECTION/BLDG", "AREA ASSIGNMENT/SECTION", "AREA"],
    },
    { label: "POSITION", aliases: ["POSITION"] },
    { label: "TIME IN", aliases: ["TIME IN"] },
    { label: "LATE PER MINUTE", aliases: ["LATE PER MINUTE"] },
    { label: "LATE RANGE", aliases: ["LATE RANGE"] },
    {
      label: "OCCURRENCE",
      aliases: ["OCCURRENCE", "OCCURENCE", "OCURRENCE"],
    },
  ].map((field) => ({
    ...field,
    index: getTardinessColumnIndex(field.aliases),
  }));
  const headerRow = document.createElement("tr");
  fields.forEach(({ label }) => {
    const cell = document.createElement("th");
    cell.scope = "col";
    cell.textContent = label;
    headerRow.appendChild(cell);
  });
  els.tardinessAreaDetailHead.replaceChildren(headerRow);
  const missingFields = fields
    .filter((field) => field.index < 0)
    .map((field) => field.label);
  els.tardinessAreaDetailBody.replaceChildren();
  els.tardinessAreaDetailNotice.textContent = "";
  els.tardinessAreaDetailNotice.classList.add("hidden");
  if (missingFields.length) {
    els.tardinessAreaDetailNotice.textContent =
      `The area detail table needs these columns: ${missingFields.join(", ")}.`;
    els.tardinessAreaDetailNotice.classList.remove("hidden");
    return;
  }

  const selectedArea = els.tardinessAreaFilter.value;
  const selectedOccurrence = els.tardinessOccurrenceFilter.value;
  const areaIndex = getTardinessColumnIndex([
    "SECTION BLDG",
    "SECTION/BLDG",
    "AREA ASSIGNMENT/SECTION",
    "AREA",
  ]);
  const occurrenceIndex = fields.find((field) =>
    field.label === "OCCURRENCE"
  )?.index ?? -1;
  const detailRows = rows.filter((row) => {
    const area = String(row[areaIndex] ?? "").trim().toUpperCase() || "(NO AREA)";
    const occurrence = occurrenceIndex >= 0
      ? String(row[occurrenceIndex] ?? "").trim().toUpperCase() ||
        "(NO OCCURRENCE)"
      : "";
    return (selectedArea === "__ALL__" || area === selectedArea) &&
      (selectedOccurrence === "__ALL__" ||
        occurrence === selectedOccurrence);
  });
  if (!detailRows.length) {
    els.tardinessAreaDetailNotice.textContent =
      `No ${getMonitoringLabel().toLowerCase()} entries match these filters.`;
    els.tardinessAreaDetailNotice.classList.remove("hidden");
    return;
  }
  detailRows.forEach((row) => {
    const tableRow = document.createElement("tr");
    const rowIndex = getStateRowIndex(row);
    const rawRow = rowIndex >= 0
      ? state.rawRows[state.rowNumbers[rowIndex] - 1] || []
      : [];
    fields.forEach((field) => {
      const cell = document.createElement("td");
      cell.textContent = formatDashboardCell(
        row[field.index],
        rawRow[field.index],
        field.label,
      );
      tableRow.appendChild(cell);
    });
    els.tardinessAreaDetailBody.appendChild(tableRow);
  });
}

function openTardinessEntryDialog() {
  if (
    !isTardinessSummaryDashboard() || isAbsentMonitoringDashboard() ||
    state.tardinessArchiveMode
  ) return;
  if (!state.headers.length) {
    toast(`Load the ${getMonitoringLabel()} Monitoring sheet before adding an entry.`);
    return;
  }
  clearTimeout(state.tardinessEmployeeLookupTimer);
  state.tardinessEmployeeLookupRequest += 1;
  els.tardinessEntryForm.reset();
  const absentDashboard = isAbsentMonitoringDashboard();
  els.tardinessEntryFields
    .querySelectorAll("[data-monitoring-entry-group]")
    .forEach((group) => {
      const isActive = group.dataset.monitoringEntryGroup ===
        (absentDashboard ? "absent" : "tardiness");
      group.classList.toggle("hidden", !isActive);
      group.querySelectorAll("input, select, textarea").forEach((control) => {
        control.disabled = !isActive;
      });
    });
  const dateInput = getMonitoringEntryControl("date");
  const today = new Date();
  today.setMinutes(today.getMinutes() - today.getTimezoneOffset());
  dateInput.value = today.toISOString().slice(0, 10);
  els.tardinessEntryMessage.textContent = "";
  els.tardinessEntryMessage.classList.remove("error");
  els.tardinessEntryMessage.classList.add("hidden");
  els.tardinessEntryEyebrow.textContent =
    `${getMonitoringLabel()} monitoring`;
  els.tardinessEntryHelp.textContent = absentDashboard
    ? "WEEK is entered manually. MONTH is filled from DATE. Employee details are matched by EMPCODE against employee records and MASTERLIST TEMPLATE."
    : "WEEK is entered manually. MONTH is filled from DATE. LATE RANGE is calculated from LABEL. Employee details are matched by EMPCODE against employee records and MASTERLIST TEMPLATE.";
  els.tardinessEntrySaveButton.disabled = false;
  els.tardinessEntrySaveButton.textContent = "Add entry";
  if (!absentDashboard) updateTardinessEntryLateRange();
  els.tardinessEntryDialog.showModal();
}

function getActiveMonitoringEntryFields() {
  const groupName = isAbsentMonitoringDashboard() ? "absent" : "tardiness";
  return els.tardinessEntryFields.querySelector(
    `[data-monitoring-entry-group="${groupName}"]`,
  );
}

function getMonitoringEntryControl(field) {
  return getActiveMonitoringEntryFields().querySelector(
    `[data-monitoring-entry-field="${field}"]`,
  );
}

function scheduleTardinessEmployeeLookup(empCode) {
  clearTimeout(state.tardinessEmployeeLookupTimer);
  const requestId = ++state.tardinessEmployeeLookupRequest;
  for (const field of ["fullname", "sectionbldg", "position"]) {
    getMonitoringEntryControl(field).value = "";
  }
  getMonitoringEntryControl("fullname").placeholder = "";
  els.tardinessEntryMessage.textContent = "";
  els.tardinessEntryMessage.classList.remove("error");
  els.tardinessEntryMessage.classList.add("hidden");
  const normalizedEmpCode = empCode.trim().toUpperCase();
  if (!normalizedEmpCode) return;
  els.tardinessEntryMessage.textContent = "Looking up employee in MIKA...";
  els.tardinessEntryMessage.classList.remove("hidden");
  state.tardinessEmployeeLookupTimer = setTimeout(
    () => lookupTardinessEmployee(normalizedEmpCode, requestId),
    450,
  );
}

function scheduleRowEmployeeLookup(control) {
  clearTimeout(state.rowEmployeeLookupTimer);
  const requestId = ++state.rowEmployeeLookupRequest;
  const fullNamePreview = els.rowFields.querySelector(
    "[data-employee-lookup-name]",
  );
  if (fullNamePreview instanceof HTMLSpanElement) {
    fullNamePreview.textContent = "";
    fullNamePreview.classList.remove("error", "success");
    fullNamePreview.classList.add("hidden");
  }
  const fullNameControl = els.rowFields.querySelector('[data-field="fullname"]');
  if (fullNameControl instanceof HTMLInputElement) {
    fullNameControl.value = "";
    fullNameControl.placeholder = "";
  }
  if (isIdrSheet()) {
    ["area", "position"].forEach((field) => {
      const fieldControl = els.rowFields.querySelector(
        `[data-field="${field}"]`,
      );
      if (fieldControl instanceof HTMLSelectElement) {
        fieldControl.value = "";
      }
    });
  }
  els.rowMessage.textContent = "";
  els.rowMessage.classList.remove("error", "success");
  els.rowMessage.classList.add("hidden");
  const empCode = control.value.trim().toUpperCase();
  if (!empCode) return;
  els.rowMessage.textContent = isIdrSheet()
    ? "Looking up employee in MIKA and MASTERLIST TEMPLATE..."
    : "Looking up employee in MIKA...";
  els.rowMessage.classList.remove("hidden");
  state.rowEmployeeLookupTimer = setTimeout(
    () => lookupRowEmployee(empCode, requestId, control),
    450,
  );
}

async function lookupRowEmployee(empCode, requestId, control) {
  const sheetName = state.sheetName;
  const spreadsheetId = state.spreadsheetId;
  try {
    const result = await api("tardinessEmployeeLookup", { sheetName, empCode });
    if (
      requestId !== state.rowEmployeeLookupRequest ||
      !els.rowDialog.open ||
      !control.isConnected ||
      state.spreadsheetId !== spreadsheetId ||
      state.sheetName !== sheetName ||
      control.value.trim().toUpperCase() !== empCode
    ) return;
    if (isIdrSheet()) {
      [
        ["area", result.employee.sectionbldg || ""],
        ["position", result.employee.position || ""],
      ].forEach(([field, value]) => {
        const fieldControl = els.rowFields.querySelector(
          `[data-field="${field}"]`,
        );
        if (!(fieldControl instanceof HTMLSelectElement)) return;
        if (value) appendDropdownOption(fieldControl, value);
        const matchingOption = [...fieldControl.options].find((option) =>
          option.value.trim().toUpperCase() === value.trim().toUpperCase()
        );
        fieldControl.value = matchingOption?.value || "";
      });
    }
    const fullNameControl = els.rowFields.querySelector('[data-field="fullname"]');
    const fullNamePreview = els.rowFields.querySelector(
      "[data-employee-lookup-name]",
    );
    if (!result.found) {
      if (fullNameControl instanceof HTMLInputElement) {
        fullNameControl.placeholder = "EMPLOYEE NOT FOUND IN MIKA";
      }
      if (fullNamePreview instanceof HTMLSpanElement) {
        fullNamePreview.textContent = "EMPLOYEE NOT FOUND IN MIKA.";
        fullNamePreview.classList.add("error");
        fullNamePreview.classList.remove("success", "hidden");
        els.rowMessage.textContent = "";
        els.rowMessage.classList.add("hidden");
      } else {
        els.rowMessage.textContent = "EMPLOYEE NOT FOUND IN MIKA.";
        els.rowMessage.classList.add("error");
      }
      return;
    }
    if (!result.employee.fullname) {
      if (fullNameControl instanceof HTMLInputElement) {
        fullNameControl.placeholder = "FULL NAME IS BLANK IN MIKA";
      }
      if (fullNamePreview instanceof HTMLSpanElement) {
        fullNamePreview.textContent = "FULL NAME IS BLANK IN MIKA.";
        fullNamePreview.classList.add("error");
        fullNamePreview.classList.remove("success", "hidden");
        els.rowMessage.textContent = "";
        els.rowMessage.classList.add("hidden");
      } else {
        els.rowMessage.textContent = "FULL NAME IS BLANK IN MIKA.";
        els.rowMessage.classList.add("error");
      }
      return;
    }
    if (isManningCrossTrainingSheet()) {
      if (fullNameControl instanceof HTMLInputElement) {
        fullNameControl.value = result.employee.fullname;
      }
      if (fullNamePreview instanceof HTMLSpanElement) {
        fullNamePreview.textContent = `${result.employee.fullname} — FOUND IN MIKA`;
        fullNamePreview.classList.add("success");
        fullNamePreview.classList.remove("error", "hidden");
      }
      els.rowMessage.textContent = "";
      els.rowMessage.classList.add("hidden");
      return;
    }
    if (
      fullNameControl instanceof HTMLInputElement &&
      !fullNameControl.value.trim()
    ) {
      fullNameControl.value = result.employee.fullname || "";
    }
    if (isIdrSheet()) {
      const missingFields = new Set(
        (result.missingFields || []).filter((field) => field !== "FULLNAME"),
      );
      if (!String(result.employee.sectionbldg ?? "").trim()) {
        missingFields.add("AREA");
      }
      if (!String(result.employee.position ?? "").trim()) {
        missingFields.add("POSITION");
      }
      els.rowMessage.textContent = missingFields.size
        ? `Employee name filled from MIKA. Could not fill ${[...missingFields].join(" and ")} from MASTERLIST TEMPLATE.`
        : "Employee name, area, and position filled automatically.";
      els.rowMessage.classList.toggle("error", missingFields.size > 0);
      els.rowMessage.classList.toggle("success", missingFields.size === 0);
      els.rowMessage.classList.remove("hidden");
      return;
    }
    if (fullNamePreview instanceof HTMLSpanElement) {
      fullNamePreview.textContent = result.employee.fullname;
      fullNamePreview.classList.add("success");
      fullNamePreview.classList.remove("error", "hidden");
      els.rowMessage.textContent = "";
      els.rowMessage.classList.add("hidden");
    } else {
      els.rowMessage.textContent = "Employee details found in MIKA.";
      els.rowMessage.classList.remove("error", "hidden");
      els.rowMessage.classList.add("success");
    }
  } catch (error) {
    if (
      requestId !== state.rowEmployeeLookupRequest ||
      !els.rowDialog.open ||
      !control.isConnected ||
      state.spreadsheetId !== spreadsheetId ||
      state.sheetName !== sheetName ||
      control.value.trim().toUpperCase() !== empCode
    ) return;
    els.rowMessage.textContent =
      error.message || "Could not look up this employee in MIKA.";
    els.rowMessage.classList.add("error");
    els.rowMessage.classList.remove("success");
  }
}

async function lookupTardinessEmployee(empCode, requestId) {
  const sheetName = state.sheetName;
  const spreadsheetId = state.spreadsheetId;
  try {
    const result = await api("tardinessEmployeeLookup", { sheetName, empCode });
    const currentEmpCode = getMonitoringEntryControl("empcode").value
      .trim().toUpperCase();
    if (
      requestId !== state.tardinessEmployeeLookupRequest ||
      !els.tardinessEntryDialog.open ||
      state.spreadsheetId !== spreadsheetId ||
      state.sheetName !== sheetName ||
      currentEmpCode !== empCode
    ) return;
    if (!result.found) {
      getMonitoringEntryControl("fullname").placeholder =
        "EMPLOYEE NOT FOUND IN EMPLOYEE RECORDS";
      els.tardinessEntryMessage.textContent =
        "EMPLOYEE NOT FOUND IN THE ASSIGNED EMPLOYEE RECORDS OR MASTERLIST TEMPLATE.";
      els.tardinessEntryMessage.classList.add("error");
      return;
    }
    for (const field of ["fullname", "sectionbldg", "position"]) {
      getMonitoringEntryControl(field).value = result.employee[field] || "";
    }
    els.tardinessEntryMessage.textContent = result.missingFields?.length
      ? `Employee name filled. Current records have no value for ${result.missingFields.join(" and ")}.`
      : "Employee details filled from current employee records.";
    els.tardinessEntryMessage.classList.toggle(
      "error",
      Boolean(result.missingFields?.length),
    );
  } catch (error) {
    const currentEmpCode = getMonitoringEntryControl("empcode").value
      .trim().toUpperCase();
    if (
      requestId !== state.tardinessEmployeeLookupRequest ||
      !els.tardinessEntryDialog.open ||
      state.spreadsheetId !== spreadsheetId ||
      state.sheetName !== sheetName ||
      currentEmpCode !== empCode
    ) return;
    els.tardinessEntryMessage.textContent =
      error.message ||
      "Could not look up this employee in the assigned employee records.";
    els.tardinessEntryMessage.classList.add("error");
  }
}

function updateTardinessEntryLateRange() {
  const labelInput = getMonitoringEntryControl("label");
  els.tardinessEntryLateRange.value =
    getTardinessLateRange(labelInput.value) || "—";
}

function formatTardinessTime(value) {
  const match = /^(\d{2}):(\d{2})$/.exec(value);
  if (!match) return value;
  const hours = Number(match[1]);
  const meridiem = hours >= 12 ? "PM" : "AM";
  const displayHours = hours % 12 || 12;
  return `${displayHours}:${match[2]} ${meridiem}`;
}

async function saveTardinessEntry(event) {
  event.preventDefault();
  if (state.savingTardinessEntry) return;
  const changes = Array.from(
    getActiveMonitoringEntryFields().querySelectorAll(
      "[data-monitoring-entry-field]",
    ),
  ).filter((control) =>
    control.dataset.monitoringEntryField !== "occurrence"
  ).map((control) => ({
    field: control.dataset.monitoringEntryField,
    value: control.type === "date"
      ? control.value
      : control.type === "time"
      ? formatTardinessTime(control.value)
      : control.value.toUpperCase(),
  }));
  const spreadsheetId = state.spreadsheetId;
  const sheetName = state.sheetName;
  const dataLoadId = state.dataLoadId;
  state.savingTardinessEntry = true;
  els.tardinessEntrySaveButton.disabled = true;
  els.tardinessEntryCancelButton.disabled = true;
  els.tardinessEntryCloseButton.disabled = true;
  els.tardinessEntrySaveButton.textContent = "Saving...";
  els.tardinessEntryMessage.textContent = "";
  els.tardinessEntryMessage.classList.remove("error");
  updateRefreshButton();
  try {
    await api(
      isAbsentMonitoringDashboard() ? "absentRowAppend" : "tardinessRowAppend",
      { sheetName, changes },
    );
    const refreshed = await loadSheetData(dataLoadId);
    els.tardinessEntryDialog.close();
    const monitoringLabel = getMonitoringLabel();
    toast(refreshed
      ? `${monitoringLabel} entry added.`
      : `${monitoringLabel} entry saved, but the table could not refresh. Use Refresh to reload it.`);
  } catch (error) {
    els.tardinessEntryMessage.textContent =
      error.message || `Could not add this ${getMonitoringLabel().toLowerCase()} entry.`;
    els.tardinessEntryMessage.classList.add("error");
  } finally {
    state.savingTardinessEntry = false;
    els.tardinessEntrySaveButton.disabled = false;
    els.tardinessEntryCancelButton.disabled = false;
    els.tardinessEntryCloseButton.disabled = false;
    els.tardinessEntrySaveButton.textContent = "Add entry";
    updateRefreshButton();
    applyPendingAppUpdate();
  }
}

function updateMomSummary(rows) {
  const metrics = getMomSummaryMetrics(rows);
  els.momSummaryTotal.textContent = String(metrics.total);
  els.momSummaryPending.textContent = String(metrics.counts.pending);
  els.momSummaryPendingPercent.textContent = `${metrics.pendingPercent}%`;
  els.momSummaryOngoing.textContent = String(metrics.counts.ongoing);
  els.momSummaryOngoingPercent.textContent = `${metrics.ongoingPercent}%`;
  els.momSummaryDone.textContent = String(metrics.counts.done);
  els.momSummaryAccomplishment.textContent = `${metrics.accomplishment}%`;
}

function getMomSummaryMetrics(rows) {
  const indexes = getMomEditableColumnIndexes();
  const concerns = indexes
    ? rows.filter((row) => String(row[indexes[1]] ?? "").trim())
    : [];
  const counts = { pending: 0, ongoing: 0, done: 0 };
  if (indexes) {
    concerns.forEach((row) => {
      const status = String(row[indexes[5]] ?? "").trim().toLowerCase();
      if (Object.prototype.hasOwnProperty.call(counts, status)) {
        counts[status] += 1;
      }
    });
  }
  const total = concerns.length;
  const pendingPercent = total ? Math.round(counts.pending / total * 100) : 0;
  const ongoingPercent = total ? Math.round(counts.ongoing / total * 100) : 0;
  const accomplishment = total ? Math.round(counts.done / total * 100) : 0;
  return {
    indexes,
    concerns,
    counts,
    total,
    pendingPercent,
    ongoingPercent,
    accomplishment,
  };
}

function updateSilYearOptions() {
  const isReportsSil = isReportsSilSheet();
  if (!isSilMasterlistSheet() && !isReportsSil) return;
  const yearSelect = isReportsSil ? els.reportsSilYearSelect : els.silYearSelect;
  const dateColumn = getSilColumns().find((column) =>
    column.label === "DATE HIRED"
  );
  const previousYear = yearSelect.value;
  const hireYears = new Set();
  if (dateColumn && dateColumn.index >= 0) {
    state.rows.forEach((row, index) => {
      const rawRow = state.rawRows[state.rowNumbers[index] - 1] || [];
      const date = parseDashboardDate(
        row[dateColumn.index],
        rawRow[dateColumn.index],
      );
      if (date) hireYears.add(date.getUTCFullYear());
    });
  }
  const years = new Set();
  if (hireYears.size) {
    const firstAnniversaryYear = Math.min(...hireYears) + 1;
    const lastAnniversaryYear = new Date().getFullYear();
    for (let year = firstAnniversaryYear; year <= lastAnniversaryYear; year++) {
      years.add(year);
    }
  }
  yearSelect.replaceChildren(new Option("All years", ""));
  [...years].sort((a, b) => b - a).forEach((year) => {
    yearSelect.add(new Option(String(year), String(year)));
  });
  yearSelect.value = years.has(Number(previousYear)) ? previousYear : "";
}

function updateIdrYearOptions() {
  if (!isIdrSheet()) return;
  const previousYear = els.idrYearFilter.value;
  const dateIndex = getIdrFieldColumnIndex("offensedate");
  const years = new Set();
  if (dateIndex >= 0) {
    state.rows.forEach((row, index) => {
      const rawRow = state.rawRows[state.rowNumbers[index] - 1] || [];
      const date = parseDashboardDate(row[dateIndex], rawRow[dateIndex]);
      if (date) years.add(date.getUTCFullYear());
    });
  }
  els.idrYearFilter.replaceChildren(new Option("All years", ""));
  [...years].sort((a, b) => b - a).forEach((year) => {
    els.idrYearFilter.add(new Option(String(year), String(year)));
  });
  els.idrYearFilter.value = years.has(Number(previousYear)) ? previousYear : "";
  els.idrYearFilter.disabled = !years.size;
}

function renderReportsSilChart(rows) {
  const rateColumn = getSilColumns().find((column) => column.label === "RATE");
  const dateColumn = getSilColumns().find((column) => column.label === "DATE HIRED");
  const selectedMonth = Number(els.reportsSilMonthSelect.value) || 0;
  const months = selectedMonth
    ? [selectedMonth]
    : Array.from({ length: 12 }, (_, index) => index + 1);
  const monthlyCents = new Map(months.map((month) => [month, 0]));
  const monthlyHC = new Map(months.map((month) => [month, 0]));
  if (rateColumn?.index >= 0 && dateColumn?.index >= 0) {
    rows.forEach((row) => {
      const rowIndex = getStateRowIndex(row);
      if (rowIndex < 0) return;
      const rawRow = state.rawRows[state.rowNumbers[rowIndex] - 1] || [];
      const hireDate = parseDashboardDate(
        row[dateColumn.index],
        rawRow[dateColumn.index],
      );
      if (!hireDate) return;
      const month = hireDate.getUTCMonth() + 1;
      if (!monthlyCents.has(month)) return;
      const amount = getSilAmountValue(
        row[rateColumn.index],
        rawRow[rateColumn.index],
      );
      if (amount === null) return;
      monthlyHC.set(month, monthlyHC.get(month) + 1);
      monthlyCents.set(month, monthlyCents.get(month) + Math.round(amount * 100));
    });
  }

  if (!dateColumn || dateColumn.index < 0) {
    els.reportsSilChartNotice.textContent = "The DATE HIRED column was not found.";
  } else if (!rateColumn || rateColumn.index < 0) {
    els.reportsSilChartNotice.textContent = "The RATE column was not found.";
  } else if (!rows.length) {
    els.reportsSilChartNotice.textContent = "No employees match the selected filters.";
  }
  els.reportsSilChartNotice.classList.toggle(
    "hidden",
    Boolean(dateColumn?.index >= 0 && rateColumn?.index >= 0 && rows.length),
  );

  const chart = els.reportsSilChart;
  chart.replaceChildren();
  const width = 960;
  const left = 112;
  const right = 170;
  const top = 25;
  const rowHeight = 33;
  const plotBottom = top + months.length * rowHeight;
  const height = Math.max(130, plotBottom + 32);
  const plotWidth = width - left - right;
  const values = [...monthlyCents.values()];
  const minAmount = Math.min(0, ...values);
  const maxAmount = Math.max(0, ...values);
  const amountRange = maxAmount - minAmount || 100;
  const zeroX = left + ((0 - minAmount) / amountRange) * plotWidth;
  const namespace = "http://www.w3.org/2000/svg";
  const makeElement = (name, attributes, text) => {
    const element = document.createElementNS(namespace, name);
    Object.entries(attributes).forEach(([key, value]) => {
      element.setAttribute(key, String(value));
    });
    if (text !== undefined) element.textContent = text;
    return element;
  };
  const axisFormat = new Intl.NumberFormat("en-US", { maximumFractionDigits: 0 });
  const amountFormat = new Intl.NumberFormat("en-US", {
    minimumFractionDigits: 2,
    maximumFractionDigits: 2,
  });

  chart.setAttribute("viewBox", `0 0 ${width} ${height}`);
  chart.setAttribute("aria-label", `Monthly SIL amount chart for ${els.reportsSilYearSelect.value || "all years"}`);
  chart.setAttribute("preserveAspectRatio", "xMinYMin meet");
  chart.append(
    makeElement("text", {
      x: width - right + 8,
      y: 15,
      class: "reports-sil-chart-column-heading",
    }, "AMOUNT"),
    makeElement("text", {
      x: width - 18,
      y: 15,
      "text-anchor": "end",
      class: "reports-sil-chart-column-heading",
    }, "TOTAL HC"),
  );

  for (let tick = 0; tick <= 4; tick += 1) {
    const x = left + (plotWidth * tick) / 4;
    const amount = minAmount + (amountRange * tick) / 4;
    chart.append(
      makeElement("line", {
        x1: x,
        y1: top,
        x2: x,
        y2: plotBottom,
        class: x === zeroX ? "reports-sil-chart-zero" : "reports-sil-chart-grid",
      }),
      makeElement("text", {
        x,
        y: plotBottom + 20,
        "text-anchor": "middle",
        class: "reports-sil-chart-axis-label",
      }, axisFormat.format(amount / 100)),
    );
  }

  months.forEach((month, index) => {
    const amount = monthlyCents.get(month);
    const y = top + index * rowHeight + 6;
    const amountX = left + ((amount - minAmount) / amountRange) * plotWidth;
    const barX = Math.min(zeroX, amountX);
    const barWidth = Math.abs(amountX - zeroX);
    const monthName = DASHBOARD_MONTH_NAMES[month - 1];
    chart.append(
      makeElement("text", {
        x: 14,
        y: y + 15,
        class: "reports-sil-chart-month",
      }, `${monthName[0].toUpperCase()}${monthName.slice(1)}`),
    );
    if (barWidth > 0) {
      chart.append(makeElement("rect", {
        x: barX,
        y,
        width: barWidth,
        height: 20,
        rx: 4,
        class: "reports-sil-chart-bar",
      }));
    }
    chart.append(makeElement("text", {
      x: width - right + 12,
      y: y + 15,
      class: "reports-sil-chart-amount",
    }, amountFormat.format(amount / 100)));
    chart.append(makeElement("text", {
      x: width - 18,
      y: y + 15,
      "text-anchor": "end",
      class: "reports-sil-chart-hc",
    }, String(monthlyHC.get(month))));
  });
}

function updateSilReportTotal(rows) {
  const total = calculateSilReportTotal(rows);
  els.silTotalAmount.textContent = new Intl.NumberFormat("en-US", {
    minimumFractionDigits: 2,
    maximumFractionDigits: 2
  }).format(total);
}

function calculateSilReportTotal(rows) {
  const rateColumn = getSilColumns().find((column) => column.label === "RATE");
  let totalCents = 0;
  if (rateColumn && rateColumn.index >= 0) {
    rows.forEach((row) => {
      const rowIndex = getStateRowIndex(row);
      if (rowIndex < 0) return;
      const rawRow = state.rawRows[state.rowNumbers[rowIndex] - 1] || [];
      const amount = getSilAmountValue(row[rateColumn.index], rawRow[rateColumn.index]);
      if (amount !== null) totalCents += Math.round(amount * 100);
    });
  }
  return totalCents / 100;
}

function filteredRows() {
  const isReportsSil = isReportsSilSheet();
  const isSummaryReport = isReportsMainFileReportSheet();
  const isAttendance = isAttendanceDashboard();
  const isAbsentAttendanceView = isAbsentMonitoringDashboard();
  const selectedIdrYear = isIdrSheet()
    ? Number(els.idrYearFilter.value) || 0
    : 0;
  const idrOffenseDateIndex = selectedIdrYear
    ? getIdrFieldColumnIndex("offensedate")
    : -1;
  const isMonitoringDashboard = isTardinessSummaryDashboard() &&
    !isAbsentAttendanceView;
  const isMomDashboard = dashboardKey(state.activeDashboard) === "dashboard 1";
  const selectedMomDate = isMomDashboard ? els.momWeekFilter.value : "";
  const selectedMonitoringWeek = isMonitoringDashboard
    ? els.monitoringWeekFilter.value
    : "";
  const selectedMonitoringDate = isMonitoringDashboard
    ? els.monitoringDateFilter.value
    : "";
  const monitoringWeekIndex = selectedMonitoringWeek
    ? getTardinessColumnIndex(["WEEK"])
    : -1;
  const monitoringDateIndex = selectedMonitoringWeek || selectedMonitoringDate
    ? getTardinessColumnIndex(["DATE"])
    : -1;
  const momDateIndex = selectedMomDate
    ? getMomDateColumnIndex()
    : -1;
  const term = isReportsSil || isSummaryReport || isMomDashboard
    ? ""
    : els.searchInput.value.trim().toLowerCase();
  const sectionFilterIndex = getSectionFilterColumnIndex();
  const selectedSection = sectionFilterIndex >= 0
    ? els.sectionFilterSelect.value.trim().toLowerCase()
    : "";
  const isSilReport = isSilMasterlistSheet() || isReportsSil;
  const monthSelect = isReportsSil ? els.reportsSilMonthSelect : els.silMonthSelect;
  const yearSelect = isReportsSil ? els.reportsSilYearSelect : els.silYearSelect;
  const selectedMonth = isSilReport ? Number(monthSelect.value) || 0 : 0;
  const selectedYear = isSilReport ? Number(yearSelect.value) || 0 : 0;
  const anniversaryYear = selectedYear || (
    isSilReport && selectedMonth ? new Date().getFullYear() : 0
  );
  const now = new Date();
  const today = createUtcDate(
    now.getFullYear(),
    now.getMonth() + 1,
    now.getDate(),
  );
  const hireDateIndex = isSilReport
    ? getSilColumns().find((column) => column.label === "DATE HIRED")?.index ?? -1
    : -1;
  let currentMomDate = "";
  const rows = state.rows.filter((row, index) => {
    let rawRow;
    if (selectedMomDate && momDateIndex >= 0) {
      rawRow = state.rawRows[state.rowNumbers[index] - 1] || [];
      const dateCellValue = String(row[momDateIndex] ?? "").trim() ||
        String(rawRow[momDateIndex] ?? "").trim();
      if (dateCellValue) {
        currentMomDate = getMomDateForRow(row, index, momDateIndex);
      }
    }
    if (term && !row.some((cell) => String(cell ?? "").toLowerCase().includes(term))) {
      return false;
    }
    if (
      selectedSection &&
      getDisplayedAreaAssignment(row, sectionFilterIndex)
        .trim()
        .toLowerCase() !== selectedSection
    ) {
      return false;
    }
    if (selectedIdrYear) {
      if (idrOffenseDateIndex < 0) return false;
      rawRow = state.rawRows[state.rowNumbers[index] - 1] || [];
      const offenseDate = parseDashboardDate(
        row[idrOffenseDateIndex],
        rawRow[idrOffenseDateIndex],
      );
      if (!offenseDate || offenseDate.getUTCFullYear() !== selectedIdrYear) {
        return false;
      }
    }
    if (isAbsentAttendanceView) {
      const dateIndex = getTardinessColumnIndex(["DATE"]);
      if (dateIndex < 0) return false;
      const rawRow = state.rawRows[state.rowNumbers[index] - 1] || [];
      const date = parseDashboardDate(row[dateIndex], rawRow[dateIndex]);
      if (!date) return false;
      const dateValue = date.toISOString().slice(0, 10);
      const fromDate = els.absentAttendanceFromDate.value;
      const toDate = els.absentAttendanceToDate.value;
      if (
        (fromDate && dateValue < fromDate) ||
        (toDate && dateValue > toDate) ||
        (fromDate && toDate && fromDate > toDate)
      ) return false;
    }
    if (selectedMomDate) {
      if (momDateIndex < 0) return false;
      if (currentMomDate !== selectedMomDate) return false;
    }
    if (selectedMonitoringWeek || selectedMonitoringDate) {
      if (monitoringDateIndex < 0) return false;
      rawRow = state.rawRows[state.rowNumbers[index] - 1] || [];
      const monitoringDate = parseDashboardDate(
        row[monitoringDateIndex],
        rawRow[monitoringDateIndex],
      );
      if (!monitoringDate) return false;
      if (selectedMonitoringWeek) {
        if (monitoringWeekIndex < 0) return false;
        const weekKey = `${monitoringDate.getUTCFullYear()}|${normalizeHeader(
          row[monitoringWeekIndex],
        )}`;
        if (weekKey !== selectedMonitoringWeek) return false;
      }
      if (
        selectedMonitoringDate &&
        monitoringDate.toISOString().slice(0, 10) !== selectedMonitoringDate
      ) return false;
    }
    if (selectedMonth || anniversaryYear) {
      if (hireDateIndex < 0) return false;
      const rawRow = state.rawRows[state.rowNumbers[index] - 1] || [];
      const hireDate = parseDashboardDate(row[hireDateIndex], rawRow[hireDateIndex]);
      if (!hireDate) return false;
      const hireMonth = hireDate.getUTCMonth() + 1;
      if (selectedMonth && hireMonth !== selectedMonth) return false;
      if (anniversaryYear) {
        if (hireDate.getUTCFullYear() >= anniversaryYear) return false;
        const anniversaryDate = getSilAnniversaryDate(hireDate, anniversaryYear);
        if (!anniversaryDate || anniversaryDate > today) return false;
      }
    }
    return true;
  });
  if (isAttendance) {
    const fullNameIndex = getAttendanceMasterlistColumns()
      .find((column) => column.label === "FULL NAME")?.index ?? -1;
    rows.sort((a, b) =>
      String(a[fullNameIndex] ?? "").trim().localeCompare(
        String(b[fullNameIndex] ?? "").trim(),
        undefined,
        { sensitivity: "base" },
      )
    );
  }
  return rows;
}

function getMomRowGroups() {
  const dateIndex = getMomDateColumnIndex();
  const groups = new Map();
  if (dateIndex < 0) return groups;
  let currentGroup = null;
  let nextGroupId = 0;
  state.rows.forEach((row, rowIndex) => {
    if (
      state.momCurrentMeetingStartRowNumber &&
      state.rowNumbers[rowIndex] >= state.momCurrentMeetingStartRowNumber
    ) {
      currentGroup = null;
      return;
    }
    const rawRow = state.rawRows[state.rowNumbers[rowIndex] - 1] || [];
    const dateWeekValue = String(row[dateIndex] ?? "").trim() ||
      String(rawRow[dateIndex] ?? "").trim();
    if (
      dateWeekValue &&
      (!currentGroup || currentGroup.value !== dateWeekValue)
    ) {
      currentGroup = {
        id: nextGroupId++,
        startRowIndex: rowIndex,
        value: dateWeekValue,
      };
    }
    if (currentGroup) groups.set(rowIndex, currentGroup);
  });
  return groups;
}

function getMomDashboardRows(rows) {
  return rows.filter((row) => {
    const rowIndex = getStateRowIndex(row);
    return rowIndex >= 0 &&
      (!state.momCurrentMeetingStartRowNumber ||
        state.rowNumbers[rowIndex] < state.momCurrentMeetingStartRowNumber);
  });
}

function renderTable() {
  const isMemberReport = isReportsMasterlistMemberSheet();
  const isMasterlistSummary =
    state.masterlistSummaryOpen && isMasterlistTemplateSheet();
  const isMasterlistAttrition =
    state.masterlistAttritionOpen && isMasterlistTemplateSheet();
  const isReportsSil = isReportsSilSheet();
  const isSummaryReport = isReportsMainFileReportSheet();
  const isMom = dashboardKey(state.activeDashboard) === "dashboard 1";
  const isIdr = isIdrSheet();
  document.body.classList.toggle("idr-dashboard-toolbar-active", isIdr);
  els.idrYearFilterWrap.classList.toggle("hidden", !isIdr);
  els.idrDashboardSummaries.classList.toggle("hidden", !isIdr);
  if (isIdr) renderIdrDashboardSummaries();
  els.tableSearchWrap.classList.toggle("hidden", isSummaryReport || isMom);
  els.summaryReportButton.classList.toggle(
    "hidden",
    !isSummaryReport && !isMom,
  );
  els.summaryReportButton.textContent = isMom
    ? "WEEKLY SUMMARY REPORT"
    : "SUMMARY REPORT";
  els.tableCard.classList.toggle("reports-summary-table-card", isSummaryReport);
  els.tableCard.classList.toggle(
    "plantilla-cross-training-table",
    isManningCrossTrainingSheet(),
  );
  updateMemberReportVisibility();
  if (isMemberReport || isMasterlistSummary) {
    updateDashboardStats([]);
    renderMemberReport();
    return;
  }
  if (isMasterlistAttrition) {
    updateDashboardStats([]);
    renderMasterlistAttrition();
    return;
  }
  if (isReportsSil) {
    updateDashboardStats(filteredRows());
    return;
  }

  const filtered = filteredRows();
  const rows = isMom ? getMomDashboardRows(filtered) : filtered;
  const currentMeetingRows = isMom && state.momCurrentMeetingStartRowNumber
    ? state.rows.filter((row, index) =>
      state.rowNumbers[index] > state.momCurrentMeetingStartRowNumber
    )
    : [];
  const visibleColumns = getVisibleColumns();
  const momEditableIndexes = new Set(
    isMom ? getMomEditableColumnIndexes() || [] : [],
  );
  const momDateIndex = isMom ? getMomDateColumnIndex() : -1;
  const momRowGroups = isMom ? getMomRowGroups() : new Map();
  const momGroupVisibleCounts = new Map();
  rows.forEach((row) => {
    const rowIndex = getStateRowIndex(row);
    const group = momRowGroups.get(rowIndex);
    if (group) {
      momGroupVisibleCounts.set(
        group.id,
        (momGroupVisibleCounts.get(group.id) || 0) + 1,
      );
    }
  });
  const renderedMomGroups = new Set();
  updateDashboardStats(isMom ? filtered : rows);

  els.tableHead.innerHTML = "";
  els.tableBody.innerHTML = "";
  const tableBodyFragment = document.createDocumentFragment();
  if (isSummaryReport) renderSummaryReport(rows);

  if (!state.headers.length) {
    els.emptyState.classList.remove("hidden");
    els.emptyState.querySelector("h2").textContent = "No header row found";
    els.emptyState.querySelector("p").textContent = "Could not find at least two distinct column labels in the first 50 rows.";
    els.searchInput.disabled = true;
    updateCrudControls();
    renderMomCurrentMeeting([]);
    return;
  }

  els.emptyState.classList.add("hidden");
  els.searchInput.disabled = false;
  updateCrudControls();
  const canEdit = !state.tardinessArchiveMode && canEditManningRows();
  const isLeaveMonitoring = isLeaveMonitoringSheet();
  const canSelectLeaveRows = isLeaveMonitoring && canEdit;
  const showDetails = isEmployeeSummarySheet() || isTardinessSummaryDashboard() ||
    isIdrSheet() || isLeaveMonitoring;
  const showActions = canEdit || showDetails;
  const isAttendance = isAttendanceDashboard();
  const canEditAttendanceCells =
    isAttendance && !state.tardinessArchiveMode &&
    !isMainFileConsolidatedAttendanceSheet();
  const attendanceDateGroups = isAttendanceGroupedDateSheet()
    ? getAttendanceVisibleDateGroups()
    : [];
  const hasGroupedAttendanceHeaders = attendanceDateGroups.length > 0;
  const attendanceDateColumns = isAttendance
    ? getAttendanceVisibleDateColumns()
    : [];
  const attendanceColumns = new Set(
    attendanceDateColumns.map((column) => column.index),
  );
  const attendanceDateColumnsByIndex = new Map(
    attendanceDateColumns.map((column) => [column.index, column]),
  );
  const attendanceMappedColumns = isAttendance
    ? getAttendanceMasterlistColumns()
    : [];
  const fullNameIndex = attendanceMappedColumns.find((column) =>
    column.label === "FULL NAME"
  )?.index ?? -1;
  const empCodeIndex = attendanceMappedColumns.find((column) =>
    column.label === "EMPCODE"
  )?.index ?? -1;
  const shiftIndex = attendanceMappedColumns.find((column) =>
    column.label === "SHIFT"
  )?.index ?? -1;
  const attendanceEmpCodeCounts = new Map();
  if (empCodeIndex >= 0) {
    state.rows.forEach((row) => {
      const empCode = String(row[empCodeIndex] ?? "").trim().toUpperCase();
      if (empCode) {
        attendanceEmpCodeCounts.set(
          empCode,
          (attendanceEmpCodeCounts.get(empCode) || 0) + 1,
        );
      }
    });
  }
  const headRow = document.createElement("tr");
  const rawHeaderRow = state.rawRows[state.headerRowNumber - 1] || [];
  if (hasGroupedAttendanceHeaders) {
    const subheaderRow = document.createElement("tr");
    const baseColumns = getMappedColumns(ATTENDANCE_MASTERLIST_COLUMNS)
      .filter((column) => column.index >= 0);
    baseColumns.forEach(({ label }) => {
      const th = document.createElement("th");
      th.textContent = label;
      th.rowSpan = 2;
      headRow.appendChild(th);
    });
    attendanceDateGroups.forEach((group) => {
      const th = document.createElement("th");
      th.className = "attendance-date-group-header";
      th.colSpan = group.columns.length;
      th.textContent = formatAttendanceDateHeader(
        group.label,
        group.rawValue,
      );
      const groupHoliday = getPhilippineHoliday(group.isoDate);
      if (groupHoliday) {
        th.classList.add(
          "attendance-holiday-date-label",
          `attendance-holiday-${groupHoliday.type}`,
        );
        th.title = groupHoliday.name;
      }
      headRow.appendChild(th);
      group.columns.forEach((column, subcolumnIndex) => {
        const subheader = document.createElement("th");
        subheader.className = "attendance-date-subheader";
        const holiday = getPhilippineHoliday(column.isoDate);
        if (holiday) {
          subheader.classList.add(`attendance-holiday-${holiday.type}`);
          subheader.title = holiday.name;
        }
        if (subcolumnIndex === 0) {
          subheader.classList.add("attendance-date-subheader-start");
        } else if (subcolumnIndex === group.columns.length - 1) {
          subheader.classList.add("attendance-date-subheader-end");
        }
        subheader.textContent = column.fieldLabel;
        subheaderRow.appendChild(subheader);
      });
    });
    if (showActions) {
      const actionHead = document.createElement("th");
      actionHead.textContent = isMasterlistDashboard()
        ? "ACTIONS"
        : isTardinessSummaryDashboard()
        ? "ACTIONS"
        : "Actions";
      actionHead.className = "actions";
      actionHead.rowSpan = 2;
      headRow.appendChild(actionHead);
    }
    els.tableHead.append(headRow, subheaderRow);
  } else {
    if (canSelectLeaveRows) {
      const selectHead = document.createElement("th");
      selectHead.className = "leave-select-cell";
      const selectAll = document.createElement("input");
      selectAll.type = "checkbox";
      selectAll.className = "leave-select-checkbox leave-select-all";
      selectAll.setAttribute("aria-label", "Select all visible leave entries");
      selectHead.appendChild(selectAll);
      headRow.appendChild(selectHead);
      selectAll.addEventListener("change", () => {
        els.tableBody.querySelectorAll(".leave-row-select").forEach((checkbox) => {
          if (checkbox.disabled) return;
          checkbox.checked = selectAll.checked;
          const rowIndex = Number(checkbox.dataset.stateRowIndex);
          const entry = getLeaveDeleteEntry(rowIndex);
          if (selectAll.checked) {
            state.selectedLeaveRows.set(entry.rowNumber, entry);
          } else {
            state.selectedLeaveRows.delete(entry.rowNumber);
          }
        });
        updateCrudControls();
        syncSelectAll();
      });
    }
    visibleColumns.forEach(({ index, label }) => {
      const th = document.createElement("th");
      th.textContent = formatDashboardDateLabel(label, rawHeaderRow[index]);
      const holiday = getPhilippineHoliday(
        attendanceDateColumnsByIndex.get(index)?.isoDate,
      );
      if (holiday) {
        th.classList.add(
          "attendance-holiday-date-label",
          `attendance-holiday-${holiday.type}`,
        );
        th.title = holiday.name;
      }
      headRow.appendChild(th);
    });
    if (showActions) {
      const actionHead = document.createElement("th");
      actionHead.textContent = isMasterlistDashboard()
        ? "ACTIONS"
        : isTardinessSummaryDashboard()
        ? "ACTIONS"
        : "Actions";
      actionHead.className = "actions";
      headRow.appendChild(actionHead);
    }
    els.tableHead.appendChild(headRow);
  }

  function syncSelectAll() {
    const selectAll = els.tableHead.querySelector(".leave-select-all");
    if (!selectAll) return;
    const rowCheckboxes = Array.from(
      els.tableBody.querySelectorAll(".leave-row-select:not(:disabled)"),
    );
    const selectedCount = rowCheckboxes.filter((checkbox) =>
      checkbox.checked
    ).length;
    selectAll.checked = rowCheckboxes.length > 0 &&
      selectedCount === rowCheckboxes.length;
    selectAll.indeterminate = selectedCount > 0 &&
      selectedCount < rowCheckboxes.length;
    selectAll.disabled = rowCheckboxes.length === 0;
  }

  rows.forEach((row) => {
    const realIndex = getStateRowIndex(row);
    const rawRow = state.rawRows[state.rowNumbers[realIndex] - 1] || [];
    const tr = document.createElement("tr");
    if (canSelectLeaveRows) {
      const selectCell = document.createElement("td");
      selectCell.className = "leave-select-cell";
      const selectCheckbox = document.createElement("input");
      const entry = getLeaveDeleteEntry(realIndex);
      selectCheckbox.type = "checkbox";
      selectCheckbox.className = "leave-select-checkbox leave-row-select";
      selectCheckbox.dataset.stateRowIndex = String(realIndex);
      selectCheckbox.checked = state.selectedLeaveRows.has(entry.rowNumber);
      selectCheckbox.disabled = !entry.empCode;
      selectCheckbox.setAttribute(
        "aria-label",
        `Select leave entry for EMPCODE ${entry.empCode || "unknown"}`,
      );
      selectCheckbox.addEventListener("change", () => {
        if (selectCheckbox.checked) {
          state.selectedLeaveRows.set(entry.rowNumber, entry);
        } else {
          state.selectedLeaveRows.delete(entry.rowNumber);
        }
        updateCrudControls();
        syncSelectAll();
      });
      selectCell.appendChild(selectCheckbox);
      tr.appendChild(selectCell);
    }
    visibleColumns.forEach(({ index, calculation, label }) => {
      const momGroup = isMom && index === momDateIndex
        ? momRowGroups.get(realIndex)
        : null;
      if (momGroup && renderedMomGroups.has(momGroup.id)) return;
      const td = document.createElement("td");
      if (momGroup) {
        renderedMomGroups.add(momGroup.id);
        td.rowSpan = momGroupVisibleCounts.get(momGroup.id) || 1;
      }
      const isShiftCell = isAttendance && index === shiftIndex;
      const isAttendanceDateCell = isAttendance && attendanceColumns.has(index);
      const attendanceDateColumn = attendanceDateColumnsByIndex.get(index);
      const attendanceField = attendanceDateColumn?.field || "astat";
      const isAttendanceDateShiftCell = isAttendanceDateCell &&
        attendanceField === "shift";
      const isAttendanceShiftCell = isShiftCell || isAttendanceDateShiftCell;
      const isAttendanceStatusCell = isAttendanceDateCell &&
        attendanceField === "astat";
      if (isAttendanceDateCell) {
        td.classList.add("attendance-date-cell");
        const holiday = getPhilippineHoliday(attendanceDateColumn?.isoDate);
        if (holiday) {
          td.classList.add(
            "attendance-holiday-cell",
            `attendance-holiday-${holiday.type}`,
          );
          td.title = holiday.name;
        }
        if (isAttendanceDateShiftCell || attendanceField === "astat") {
          td.classList.add("attendance-date-cell-start");
        } else if (attendanceField === "remarks") {
          td.classList.add("attendance-date-cell-end");
        }
      }
      if (
        canEditAttendanceCells &&
        (isAttendanceShiftCell || isAttendanceStatusCell)
      ) {
        const select = document.createElement("select");
        const value = String(row[index] ?? "");
        const employeeName = String(row[fullNameIndex] ?? "").trim();
        const empCode = String(row[empCodeIndex] ?? "").trim();
        const isUniqueEmpCode = Boolean(empCode) &&
          attendanceEmpCodeCounts.get(empCode.toUpperCase()) === 1;
        const dateLabel = attendanceDateColumn
          ? formatAttendanceDateHeader(
            attendanceDateColumn.label,
            attendanceDateColumn.rawValue,
          )
          : "";
        const fieldLabel = attendanceDateColumn?.fieldLabel || "A.STAT";
        select.className = "attendance-category-select";
        select.disabled = !isUniqueEmpCode;
        td.classList.add("attendance-editable-cell");
        select.setAttribute(
          "aria-label",
          `${isShiftCell ? "Shift" : `${dateLabel} ${fieldLabel}`}${employeeName ? ` for ${employeeName}` : ""}`,
        );
        select.title = isUniqueEmpCode
          ? `${employeeName ? `${employeeName} — ` : ""}${isShiftCell ? "SHIFT" : `${dateLabel} — ${fieldLabel}`}`
          : "Cannot edit: EMPCODE is missing or not unique.";
        const cellHoliday = getPhilippineHoliday(
          attendanceDateColumn?.isoDate,
        );
        if (cellHoliday) select.title += ` — ${cellHoliday.name}`;
        select.dataset.savedValue = value;
        const emptyOption = document.createElement("option");
        emptyOption.value = "";
        emptyOption.hidden = true;
        select.appendChild(emptyOption);
        const dropdownField = isAttendanceShiftCell
          ? "shift"
          : "attendancecategory";
        const options = getDashboardDropdownOptionValues(
          dropdownField,
          isAttendanceShiftCell
            ? ATTENDANCE_SHIFT_OPTIONS
            : ATTENDANCE_CELL_CATEGORIES,
        );
        options.forEach((category) => {
          const option = document.createElement("option");
          option.value = category;
          option.textContent = category;
          select.appendChild(option);
        });
        if (value && !options.includes(value)) {
          const currentOption = document.createElement("option");
          currentOption.value = value;
          currentOption.textContent = value;
          currentOption.selected = true;
          select.appendChild(currentOption);
        } else {
          select.value = value;
        }
        select.addEventListener("change", () =>
          saveAttendanceCell(
            select,
            empCode,
            index,
            dateLabel,
            attendanceDateColumn?.isoDate || "",
            isAttendanceShiftCell ? "shift" : attendanceField,
          )
        );
        td.appendChild(addDropdownOptionEditor(
          select,
          dropdownField,
          isAttendanceShiftCell ? "SHIFT" : fieldLabel,
        ));
      } else if (canEditAttendanceCells && isAttendanceDateCell) {
        const input = document.createElement("input");
        const value = String(row[index] ?? "");
        const employeeName = String(row[fullNameIndex] ?? "").trim();
        const empCode = String(row[empCodeIndex] ?? "").trim();
        const isUniqueEmpCode = Boolean(empCode) &&
          attendanceEmpCodeCounts.get(empCode.toUpperCase()) === 1;
        const dateLabel = formatAttendanceDateHeader(
          attendanceDateColumn.label,
          attendanceDateColumn.rawValue,
        );
        const fieldLabel = attendanceDateColumn.fieldLabel;
        input.type = "text";
        input.className = `attendance-text-input attendance-${attendanceField}`;
        input.value = value;
        input.maxLength = 5000;
        input.disabled = !isUniqueEmpCode;
        input.dataset.savedValue = value;
        input.value = value.toUpperCase();
        input.addEventListener("input", () => {
          input.value = input.value.toUpperCase();
        });
        input.setAttribute(
          "aria-label",
          `${dateLabel} ${fieldLabel}${employeeName ? ` for ${employeeName}` : ""}`,
        );
        input.title = isUniqueEmpCode
          ? `${employeeName ? `${employeeName} — ` : ""}${dateLabel} — ${fieldLabel}`
          : "Cannot edit: EMPCODE is missing or not unique.";
        const cellHoliday = getPhilippineHoliday(
          attendanceDateColumn.isoDate,
        );
        if (cellHoliday) input.title += ` — ${cellHoliday.name}`;
        td.classList.add("attendance-editable-cell");
        input.addEventListener("change", () =>
          saveAttendanceCell(
            input,
            empCode,
            index,
            dateLabel,
            attendanceDateColumn.isoDate,
            attendanceField,
          )
        );
        td.appendChild(input);
      } else if (isMom && momEditableIndexes.has(index)) {
        const cellRowIndex = momGroup?.startRowIndex ?? realIndex;
        const cellRow = state.rows[cellRowIndex];
        const cellRawRow = state.rawRows[state.rowNumbers[cellRowIndex] - 1] || [];
        const value = String(cellRow[index] ?? "");
        const displayValue = formatDashboardCell(
          value,
          cellRawRow[index],
          state.headers[index],
        );
        showMomCellDisplay(
          td,
          index,
          displayValue,
          cellRowIndex,
          null,
          label || state.headers[index],
          value,
        );
      } else {
        const isCrossTrainingLookupField = isManningCrossTrainingSheet() &&
          ["areaassignmentsection", "position"].includes(normalizeHeader(label));
        td.textContent = isCrossTrainingLookupField
          ? getDisplayedCrossTrainingFieldValue(
            row,
            index,
            normalizeHeader(label),
          )
          : calculation === "sil-amount"
          ? calculateSilAmount(row[index], rawRow[index])
          : formatDashboardCell(row[index], rawRow[index], state.headers[index]);
        td.title = td.textContent;
      }
      tr.appendChild(td);
    });
    if (showActions) {
      const actions = document.createElement("td");
      actions.className = "actions";
      if (showDetails) {
        const detailsButton = document.createElement("button");
        detailsButton.className = "row-action";
        detailsButton.type = "button";
        detailsButton.title = "View details";
        detailsButton.setAttribute("aria-label", "View row details");
        detailsButton.innerHTML = `<svg viewBox="0 0 24 24" aria-hidden="true"><rect x="4.5" y="4.5" width="15" height="15" rx="2"/><path d="M9 9h6M9 12h6M9 15h4"/></svg>`;
        detailsButton.addEventListener("click", () => openDetailsDrawer(realIndex));
        actions.appendChild(detailsButton);
      }
      if (isMasterlistTemplateSheet()) {
        const editButton = document.createElement("button");
        editButton.className = "row-action";
        editButton.type = "button";
        editButton.title = "Edit Masterlist entry";
        editButton.setAttribute("aria-label", "Edit Masterlist entry");
        editButton.innerHTML = `<svg viewBox="0 0 24 24" aria-hidden="true"><path d="M12 20h9"/><path d="M16.5 3.5a2.1 2.1 0 0 1 3 3L8 18l-4 1 1-4Z"/></svg>`;
        editButton.addEventListener("click", () => openRowDialog(realIndex));
        actions.appendChild(editButton);

        const inactiveEditButton = document.createElement("button");
        inactiveEditButton.className = "row-action inactive-edit";
        inactiveEditButton.type = "button";
        inactiveEditButton.title = "Edit inactive details";
        inactiveEditButton.setAttribute("aria-label", "Edit inactive details");
        inactiveEditButton.innerHTML = `<svg viewBox="0 0 24 24" aria-hidden="true"><path d="M6 3h8l4 4v14H6z"/><path d="M14 3v5h5"/><path d="m9 15 2 2 4-4"/></svg>`;
        inactiveEditButton.addEventListener("click", () =>
          openRowDialog(realIndex, "inactive")
        );
        actions.appendChild(inactiveEditButton);
      }
      if (
        isTardinessSummaryDashboard() && !isAbsentMonitoringDashboard() &&
        !state.tardinessArchiveMode
      ) {
        const editButton = document.createElement("button");
        editButton.className = "row-action";
        editButton.type = "button";
        editButton.title = `Edit ${getMonitoringLabel().toLowerCase()} details`;
        editButton.setAttribute(
          "aria-label",
          `Edit ${getMonitoringLabel().toLowerCase()} details`,
        );
        editButton.innerHTML = `<svg viewBox="0 0 24 24" aria-hidden="true"><path d="M12 20h9"/><path d="M16.5 3.5a2.1 2.1 0 0 1 3 3L8 18l-4 1 1-4Z"/></svg>`;
        editButton.addEventListener("click", () =>
          openTardinessEditDrawer(realIndex)
        );
        actions.appendChild(editButton);
      }
      if (canEdit) {
        const editButton = document.createElement("button");
        editButton.className = "row-action";
        editButton.type = "button";
        editButton.title = "Edit row";
        editButton.setAttribute("aria-label", "Edit row");
        editButton.innerHTML = `<svg viewBox="0 0 24 24" aria-hidden="true"><path d="M12 20h9"/><path d="M16.5 3.5a2.1 2.1 0 0 1 3 3L8 18l-4 1 1-4Z"/></svg>`;
        editButton.addEventListener("click", () => openRowDialog(realIndex));
        actions.appendChild(editButton);

        const deleteButton = document.createElement("button");
        deleteButton.className = "row-action delete";
        deleteButton.type = "button";
        deleteButton.title = "Delete row";
        deleteButton.setAttribute("aria-label", "Delete row");
        deleteButton.innerHTML = `<svg viewBox="0 0 24 24" aria-hidden="true"><path d="M4 7h16"/><path d="M10 11v6M14 11v6"/><path d="m6 7 1 14h10l1-14M9 7V4h6v3"/></svg>`;
        deleteButton.addEventListener("click", () => deleteRow(realIndex));
        actions.appendChild(deleteButton);
      }
      tr.appendChild(actions);
    }
    tableBodyFragment.appendChild(tr);
  });
  els.tableBody.replaceChildren(tableBodyFragment);
  syncSelectAll();
  renderMomCurrentMeeting(currentMeetingRows);
}

function getLeaveDeleteEntry(rowIndex) {
  const empCodeIndex = state.headers.findIndex((header) =>
    normalizeHeader(header) === "empcode"
  );
  const row = state.rows[rowIndex] || [];
  return {
    empCode: String(row[empCodeIndex] ?? "").trim(),
    recordSnapshot: row.map((value) => String(value ?? "")),
    rowNumber: state.rowNumbers[rowIndex],
  };
}

function createMomCellEditor(columnIndex, value) {
  const header = normalizeHeader(state.headers[columnIndex]);
  const isStatus = header === "statusremarks";
  const isImplementationDate = header === "dateofimplementation";
  const editorValue = isStatus ? String(value ?? "").toUpperCase() : value;
  const editor = isStatus
    ? document.createElement("select")
    : isImplementationDate
    ? document.createElement("input")
    : document.createElement("textarea");
  if (isImplementationDate) editor.type = "date";
  editor.className = isStatus
    ? "mom-cell-editor mom-status-select"
    : "mom-cell-editor";
  editor.setAttribute("aria-label", state.headers[columnIndex]);
  if (isStatus) {
    const statusOptions = getDashboardDropdownOptionValues(
      "statusremarks",
      MOM_STATUS_OPTIONS,
    );
    const emptyOption = document.createElement("option");
    emptyOption.value = "";
    emptyOption.textContent = "Select";
    editor.appendChild(emptyOption);
    statusOptions.forEach((status) => {
      const option = document.createElement("option");
      option.value = status;
      option.textContent = status;
      editor.appendChild(option);
    });
    if (editorValue && !statusOptions.includes(editorValue)) {
      const option = document.createElement("option");
      option.value = editorValue;
      option.textContent = editorValue;
      editor.appendChild(option);
    }
  }
  editor.value = editorValue;
  editor.dataset.savedValue = editorValue;
  editor.disabled = state.savingMomRows;
  if (isImplementationDate) {
    attachFormattedDatePicker(editor, state.headers[columnIndex]);
  }
  if (editor instanceof HTMLTextAreaElement) {
    editor.rows = 1;
    requestAnimationFrame(() => {
      if (editor.isConnected) fitMomTextarea(editor);
    });
  }
  return editor;
}

function fitMomTextarea(editor) {
  editor.style.height = "auto";
  editor.style.height = `${Math.min(editor.scrollHeight, 72)}px`;
}

function showMomCellDisplay(
  td,
  columnIndex,
  value,
  savedRowIndex = null,
  draft = null,
  label = state.headers[columnIndex],
  editValue = value,
) {
  const display = document.createElement("button");
  display.className = "mom-cell-display";
  display.type = "button";
  const isEmptyDraft = savedRowIndex === null && draft &&
    !String(value ?? "").trim();
  display.textContent = isEmptyDraft ? "Click to add" : String(value ?? "");
  if (isEmptyDraft) display.classList.add("mom-cell-display-placeholder");
  display.title = "Click to edit";
  display.setAttribute(
    "aria-label",
    `Edit ${label}${value ? `: ${value}` : " (blank)"}`,
  );
  display.addEventListener("click", () => {
    const header = normalizeHeader(state.headers[columnIndex]);
    const isStatus = header === "statusremarks";
    const isImplementationDate = header === "dateofimplementation";
    let editorValue = editValue;
    if (isImplementationDate) {
      const rawRow = savedRowIndex === null
        ? null
        : state.rawRows[state.rowNumbers[savedRowIndex] - 1] || null;
      const rawValue = rawRow?.[columnIndex];
      editorValue = momDateInputValue(
        editValue,
        rawValue === undefined || rawValue === null || rawValue === ""
          ? editValue
          : rawValue,
      );
    }
    const editor = createMomCellEditor(columnIndex, editorValue);
    if (editor instanceof HTMLTextAreaElement) {
      editor.addEventListener("input", () => fitMomTextarea(editor));
    }
    if (savedRowIndex !== null) {
      if (isStatus) {
        editor.addEventListener("change", () =>
          saveMomCell(editor, savedRowIndex, columnIndex)
        );
        editor.addEventListener("blur", () => {
          if (editor.value === editor.dataset.savedValue) {
            showMomCellDisplay(
              td,
              columnIndex,
              value,
              savedRowIndex,
              null,
              label,
              editValue,
            );
          }
        });
      } else {
        if (isImplementationDate) {
          editor.addEventListener("change", () =>
            saveMomCell(editor, savedRowIndex, columnIndex)
          );
        } else {
          editor.addEventListener("blur", () =>
            saveMomCell(editor, savedRowIndex, columnIndex)
          );
        }
      }
    } else {
      let committed = false;
      const commitDraft = () => {
        if (committed) return;
        committed = true;
        const value = isImplementationDate
          ? editor.value
          : editor.value.toUpperCase();
        editor.value = value;
        draft.values[columnIndex] = value;
        updateMomSaveButton();
        showMomCellDisplay(
          td,
          columnIndex,
          formatDashboardCell(
            value,
            value,
            state.headers[columnIndex],
          ),
          null,
          draft,
          label,
          value,
        );
      };
      if (isStatus || isImplementationDate) {
        editor.addEventListener("change", commitDraft);
      }
      editor.addEventListener("blur", commitDraft);
    }
    td.replaceChildren(isStatus
      ? addDropdownOptionEditor(
        editor,
        "statusremarks",
        state.headers[columnIndex],
      )
      : isImplementationDate
      ? editor.parentElement
      : editor);
    if (isImplementationDate) {
      editor.parentElement?.querySelector(".date-picker-display")?.focus();
    } else {
      editor.focus();
    }
  });
  td.replaceChildren(display);
}

function createMomDraftRow() {
  return { values: Array(state.headers.length).fill("") };
}

function updateMomSaveButton() {
  if (!els.momSaveRowsButton) return;
  const hasValues = state.momDraftRows.some((draft) =>
    draft.values.some((value) => String(value ?? "").trim())
  );
  els.momSaveRowsButton.disabled = state.savingMomRows ||
    state.savingMomCells > 0 || !hasValues ||
    !getMomEditableColumnIndexes();
}

function addMomDraftRow() {
  if (
    dashboardKey(state.activeDashboard) !== "dashboard 1" ||
    !getMomEditableColumnIndexes() ||
    state.savingMomRows ||
    state.savingMomCells > 0 ||
    state.momDraftRows.length >= 100
  ) return;
  state.momDraftRows.push(createMomDraftRow());
  renderTable();
}

function renderMomCurrentMeeting(rows) {
  const isMom = dashboardKey(state.activeDashboard) === "dashboard 1";
  const indexes = isMom ? getMomEditableColumnIndexes() : null;
  els.momCurrentMeetingSection.classList.toggle("hidden", !isMom || !indexes);
  els.momCurrentMeetingHead.replaceChildren();
  els.momCurrentMeetingBody.replaceChildren();
  if (!indexes) {
    updateMomSaveButton();
    return;
  }

  const header = document.createElement("tr");
  MOM_EDITABLE_HEADERS.forEach((label) => {
    const th = document.createElement("th");
    th.textContent = label;
    header.appendChild(th);
  });
  els.momCurrentMeetingHead.appendChild(header);

  const meetingRows = [
    ...rows.flatMap((row) => {
      const rowIndex = getStateRowIndex(row);
      return rowIndex < 0 ? [] : [{ row, rowIndex }];
    }),
    ...state.momDraftRows.map((draft) => ({ draft })),
  ];
  meetingRows.forEach((meetingRow, meetingIndex) => {
    const tr = document.createElement("tr");
    const savedRowIndex = Number.isInteger(meetingRow.rowIndex)
      ? meetingRow.rowIndex
      : null;
    const row = savedRowIndex === null
      ? null
      : state.rows[savedRowIndex];
    const draft = meetingRow.draft || null;
    tr.className = savedRowIndex === null ? "mom-draft-row" : "mom-saved-row";
    indexes.forEach((columnIndex) => {
      if (columnIndex === indexes[0] && meetingIndex > 0) return;
      const value = savedRowIndex === null
        ? String(draft.values[columnIndex] ?? "")
        : String(row[columnIndex] ?? "");
      const rawRow = savedRowIndex === null
        ? null
        : state.rawRows[state.rowNumbers[savedRowIndex] - 1] || null;
      const td = document.createElement("td");
      if (columnIndex === indexes[0] && meetingIndex === 0) {
        td.rowSpan = meetingRows.length;
      }
      showMomCellDisplay(
        td,
        columnIndex,
        formatDashboardCell(
          value,
          rawRow?.[columnIndex] ?? value,
          state.headers[columnIndex],
        ),
        savedRowIndex,
        draft,
        undefined,
        value,
      );
      tr.appendChild(td);
    });
    els.momCurrentMeetingBody.appendChild(tr);
  });
  updateMomSaveButton();
}

async function saveMomCell(editor, rowIndex, columnIndex) {
  const value = normalizeHeader(state.headers[columnIndex]) ===
      "dateofimplementation"
    ? editor.value
    : editor.value.toUpperCase();
  editor.value = value;
  const previousValue = editor.dataset.savedValue ?? "";
  if (value === previousValue) {
    const cell = editor.closest("td");
    if (cell) {
      const rawRow = state.rawRows[state.rowNumbers[rowIndex] - 1] || [];
      showMomCellDisplay(
        cell,
        columnIndex,
        formatDashboardCell(value, rawRow[columnIndex], state.headers[columnIndex]),
        rowIndex,
        null,
        undefined,
        value,
      );
    }
    return;
  }
  const rowNumber = state.rowNumbers[rowIndex];
  if (!Number.isInteger(rowNumber)) {
    editor.value = previousValue;
    syncFormattedDatePicker(editor);
    toast("Could not identify this M.O.M row. Refresh the table and try again.");
    return;
  }

  const spreadsheetId = state.spreadsheetId;
  const sheetName = state.sheetName;
  const cell = editor.closest("td");
  state.savingMomCells += 1;
  editor.disabled = true;
  updateCrudControls();
  updateRefreshButton();
  if (cell) cell.dataset.saveState = "saving";
  try {
    await api("momCellUpdate", {
      sheetName,
      rowNumber,
      columnIndex,
      value,
    }, {
      onQueued: () => {
        if (cell) cell.dataset.saveState = "queued";
      },
    });
    if (
      state.spreadsheetId === spreadsheetId &&
      state.sheetName === sheetName &&
      state.rowNumbers[rowIndex] === rowNumber
    ) {
      state.rows[rowIndex][columnIndex] = value;
      const rawRow = state.rawRows[rowNumber - 1];
      if (rawRow) rawRow[columnIndex] = value;
      editor.dataset.savedValue = value;
      if (columnIndex === getMomDateColumnIndex()) {
        updateMomWeekOptions();
        renderTable();
      } else if (cell) {
        cell.removeAttribute("data-save-state");
        const updatedRawRow = state.rawRows[rowNumber - 1] || [];
        showMomCellDisplay(
          cell,
          columnIndex,
          formatDashboardCell(value, updatedRawRow[columnIndex], state.headers[columnIndex]),
          rowIndex,
          null,
          undefined,
          value,
        );
      }
      if (dashboardKey(state.activeDashboard) === "dashboard 1") {
        updateMomSummary(filteredRows());
      }
    }
  } catch (error) {
    editor.value = previousValue;
    syncFormattedDatePicker(editor);
    if (cell) cell.dataset.saveState = "error";
    toast(error.message || "Could not save this M.O.M cell.");
  } finally {
    editor.disabled = false;
    state.savingMomCells = Math.max(0, state.savingMomCells - 1);
    updateCrudControls();
    updateRefreshButton();
    applyPendingAppUpdate();
  }
}

async function saveMomDraftRows() {
  const indexes = getMomEditableColumnIndexes();
  if (
    dashboardKey(state.activeDashboard) !== "dashboard 1" ||
    !indexes ||
    state.savingMomRows ||
    state.savingMomCells > 0
  ) return;
  const drafts = state.momDraftRows.filter((draft) =>
    draft.values.some((value) => String(value ?? "").trim())
  );
  if (!drafts.length) return;
  const rows = drafts.map((draft) => ({
    dateWeek: String(draft.values[indexes[0]] ?? "").toUpperCase(),
    concern: String(draft.values[indexes[1]] ?? "").toUpperCase(),
    action: String(draft.values[indexes[2]] ?? "").toUpperCase(),
    responsible: String(draft.values[indexes[3]] ?? "").toUpperCase(),
    dateOfImplementation: String(draft.values[indexes[4]] ?? "").toUpperCase(),
    statusRemarks: String(draft.values[indexes[5]] ?? "").toUpperCase(),
  }));
  const currentMeetingHasRows = state.momCurrentMeetingStartRowNumber &&
    state.rowNumbers.some((rowNumber) =>
      rowNumber > state.momCurrentMeetingStartRowNumber
    );
  if (
    (!state.momCurrentMeetingStartRowNumber || !currentMeetingHasRows) &&
    !rows[0].dateWeek.trim()
  ) {
    toast("Enter the DATE/WEEK value in the first row before saving.");
    return;
  }
  const allowedMomStatuses = getDashboardDropdownOptionValues(
    "statusremarks",
    MOM_STATUS_OPTIONS,
  );
  if (
    rows.some(({ statusRemarks }) =>
      statusRemarks && !allowedMomStatuses.includes(statusRemarks.toUpperCase())
    )
  ) {
    toast("Choose Pending, Ongoing, or Done for STATUS REMARKS.");
    return;
  }

  const spreadsheetId = state.spreadsheetId;
  const sheetName = state.sheetName;
  state.savingMomRows = true;
  updateCrudControls();
  updateRefreshButton();
  renderMomCurrentMeeting(
    state.momCurrentMeetingStartRowNumber
      ? state.rows.filter((row, index) =>
        state.rowNumbers[index] > state.momCurrentMeetingStartRowNumber
      )
      : [],
  );
  try {
    await api("momAppend", { sheetName, rows });
    if (state.spreadsheetId === spreadsheetId && state.sheetName === sheetName) {
      state.momDraftRows = [createMomDraftRow()];
      const refreshed = await loadSheetData();
      toast(refreshed
        ? "Current meeting rows saved."
        : "Current meeting rows were saved, but the table could not refresh. Use Refresh to reload them.");
    } else {
      toast("Current meeting rows saved.");
    }
  } catch (error) {
    toast(error.message || "Could not save the current meeting rows.");
  } finally {
    state.savingMomRows = false;
    updateCrudControls();
    updateRefreshButton();
    applyPendingAppUpdate();
    if (state.spreadsheetId === spreadsheetId && state.sheetName === sheetName) {
      renderTable();
    }
  }
}

function getIdrSummaryDisplayValue(
  sourceRow,
  column,
  offenseDateIndex,
  suspensionDateIndex,
  remarksIndex,
) {
  if (column.key === "aging") {
    return offenseDateIndex < 0
      ? "N/A"
      : getIdrAgingValue(
        sourceRow[offenseDateIndex],
        sourceRow[remarksIndex],
        sourceRow[suspensionDateIndex],
      );
  }
  if (column.index < 0) return "";
  const value = sourceRow[column.index];
  if (column.key === "offenseDate") {
    const date = parseDashboardDate(value, value);
    return date ? formatDashboardDate(date) : String(value ?? "");
  }
  return String(value ?? "");
}

function getIdrSummaryFilterKey(value) {
  const text = String(value ?? "").trim();
  return text ? `value:${text.toLocaleLowerCase()}` : "__BLANK__";
}

function renderIdrSummary(rows) {
  const summaryRows = getIdrSummaryRowsForArea(rows);
  const columns = IDR_SUMMARY_COLUMNS.map((column) => ({
    ...column,
    index: column.derived
      ? -1
      : column.aliases
        .map((alias) =>
          state.headers.findIndex((header) =>
            normalizeHeader(header) === normalizeHeader(alias)
          )
        )
        .find((index) => index >= 0) ?? -1,
  }));
  const offenseDateIndex = columns.find(({ key }) =>
    key === "offenseDate"
  )?.index ?? -1;
  const suspensionDateIndex = columns.find(({ key }) =>
    key === "sectionHeadApprovedDate"
  )?.index ?? -1;
  const remarksIndex = columns.find(({ key }) =>
    key === "remarks"
  )?.index ?? -1;
  const agingColumn = columns.find(({ key }) => key === "aging");
  const filterColumns = columns.filter((column) =>
    column.derived || column.index >= 0
  );
  const previousFilterColumn = els.idrSummaryFilterColumn.value;
  els.idrSummaryFilterColumn.replaceChildren(
    new Option("ALL HEADERS", ""),
    ...filterColumns.map((column) =>
      new Option(column.label.toUpperCase(), column.key)
    ),
  );
  const filterColumn = filterColumns.find((column) =>
    column.key === previousFilterColumn
  );
  els.idrSummaryFilterColumn.value = filterColumn?.key || "";

  const previousFilterValue = els.idrSummaryFilterValue.value;
  const filterValues = new Map();
  if (filterColumn) {
    summaryRows.forEach((sourceRow) => {
      const value = getIdrSummaryDisplayValue(
        sourceRow,
        filterColumn,
        offenseDateIndex,
        suspensionDateIndex,
        remarksIndex,
      ).trim();
      const key = getIdrSummaryFilterKey(value);
      if (!filterValues.has(key)) {
        filterValues.set(key, value || "(BLANK)");
      }
    });
    const sortedFilterValues = [...filterValues.entries()]
      .sort(([, first], [, second]) =>
        first.localeCompare(second, undefined, { sensitivity: "base" })
      );
    els.idrSummaryFilterValue.replaceChildren(
      new Option("ALL VALUES", "__ALL__"),
      ...sortedFilterValues.map(([key, value]) => new Option(value, key)),
    );
    els.idrSummaryFilterValue.disabled = !sortedFilterValues.length;
    els.idrSummaryFilterValue.value = filterValues.has(previousFilterValue)
      ? previousFilterValue
      : "__ALL__";
  } else {
    els.idrSummaryFilterValue.replaceChildren(
      new Option("SELECT A HEADER FIRST", "__ALL__"),
    );
    els.idrSummaryFilterValue.disabled = true;
  }
  const selectedFilterValue = els.idrSummaryFilterValue.value;
  const headerFilteredRows = summaryRows.filter((sourceRow) =>
    !filterColumn ||
    selectedFilterValue === "__ALL__" ||
    getIdrSummaryFilterKey(
      getIdrSummaryDisplayValue(
        sourceRow,
        filterColumn,
        offenseDateIndex,
        suspensionDateIndex,
        remarksIndex,
      ),
    ) === selectedFilterValue
  );
  const previousAgingFilter = els.idrSummaryAgingFilter.value;
  const agingValues = new Map();
  if (agingColumn) {
    headerFilteredRows.forEach((sourceRow) => {
      const value = getIdrSummaryDisplayValue(
        sourceRow,
        agingColumn,
        offenseDateIndex,
        suspensionDateIndex,
        remarksIndex,
      ).trim();
      const key = getIdrSummaryFilterKey(value);
      if (!agingValues.has(key)) agingValues.set(key, value || "(BLANK)");
    });
  }
  const sortedAgingValues = [...agingValues.entries()].sort(([, first], [, second]) => {
    const firstDays = Number.parseInt(first, 10);
    const secondDays = Number.parseInt(second, 10);
    if (Number.isFinite(firstDays) && Number.isFinite(secondDays)) {
      return firstDays - secondDays;
    }
    if (Number.isFinite(firstDays)) return -1;
    if (Number.isFinite(secondDays)) return 1;
    return first.localeCompare(second, undefined, { sensitivity: "base" });
  });
  els.idrSummaryAgingFilter.replaceChildren(
    new Option("ALL AGING", "__ALL__"),
    ...sortedAgingValues.map(([key, value]) => new Option(value, key)),
  );
  els.idrSummaryAgingFilter.value = agingValues.has(previousAgingFilter)
    ? previousAgingFilter
    : "__ALL__";
  const selectedAgingFilter = els.idrSummaryAgingFilter.value;
  const visibleRows = headerFilteredRows.filter((sourceRow) =>
    !agingColumn ||
    selectedAgingFilter === "__ALL__" ||
    getIdrSummaryFilterKey(
      getIdrSummaryDisplayValue(
        sourceRow,
        agingColumn,
        offenseDateIndex,
        suspensionDateIndex,
        remarksIndex,
      ),
    ) === selectedAgingFilter
  );
  const headcount = countDashboardHeadcount(visibleRows);
  els.idrSummaryHeadcount.textContent = headcount === null
    ? "—"
    : String(headcount);
  const missingHeaders = columns
    .filter((column) => !column.derived && column.index < 0)
    .map((column) => column.label);
  const notices = [];
  if (missingHeaders.length) {
    notices.push(
      `Could not find these IDR columns: ${missingHeaders.join(", ")}.`,
    );
  }
  if (!rows.length) {
    notices.push("No IDR entries match the current search.");
  } else if (!summaryRows.length) {
    notices.push("No IDR records match the selected area.");
  } else if (!visibleRows.length) {
    if (filterColumn && selectedFilterValue !== "__ALL__") {
      notices.push(
        `No IDR records match the selected ${filterColumn.label} value.`,
      );
    }
    if (selectedAgingFilter !== "__ALL__") {
      notices.push("No IDR records match the selected aging.");
    }
  }
  els.idrSummaryNotice.textContent = notices.join(" ");
  els.idrSummaryNotice.classList.toggle("hidden", !notices.length);

  const headerRow = document.createElement("tr");
  columns.forEach(({ label }) => {
    const cell = document.createElement("th");
    cell.scope = "col";
    cell.textContent = label;
    headerRow.appendChild(cell);
  });
  els.idrSummaryHead.replaceChildren(headerRow);
  if (!visibleRows.length) {
    const row = document.createElement("tr");
    const cell = document.createElement("td");
    cell.colSpan = columns.length;
    cell.textContent = !rows.length
      ? "No matching IDR records."
      : !summaryRows.length
        ? "No IDR records match the selected area."
        : "No IDR records match the selected filter.";
    row.appendChild(cell);
    els.idrSummaryBody.replaceChildren(row);
    return;
  }

  const body = document.createDocumentFragment();
  visibleRows.forEach((sourceRow) => {
    const row = document.createElement("tr");
    columns.forEach((column) => {
      const cell = document.createElement("td");
      cell.textContent = getIdrSummaryDisplayValue(
        sourceRow,
        column,
        offenseDateIndex,
        suspensionDateIndex,
        remarksIndex,
      );
      row.appendChild(cell);
    });
    body.appendChild(row);
  });
  els.idrSummaryBody.replaceChildren(body);
}

function getIdrAgingValue(rawDate, remarks, suspensionDateValue) {
  const offenseDate = parseDashboardDate(rawDate, rawDate);
  if (!offenseDate) return "N/A";
  const isServedClosed = normalizeIdrSummaryText(remarks)
    .replace(/\s*\/\s*/g, "/") === "SERVED/CLOSED";
  const agingEndDate = isServedClosed
    ? parseIdrSuspensionEndDate(suspensionDateValue)
    : new Date();
  if (!agingEndDate) return "N/A";
  const agingEndDateSerial = isServedClosed
    ? Date.UTC(
      agingEndDate.getUTCFullYear(),
      agingEndDate.getUTCMonth(),
      agingEndDate.getUTCDate(),
    )
    : Date.UTC(
      agingEndDate.getFullYear(),
      agingEndDate.getMonth(),
      agingEndDate.getDate(),
    );
  const offenseDateSerial = Date.UTC(
    offenseDate.getUTCFullYear(),
    offenseDate.getUTCMonth(),
    offenseDate.getUTCDate(),
  );
  const days = Math.max(
    0,
    Math.floor((agingEndDateSerial - offenseDateSerial) / 86_400_000),
  );
  return `${days} days`;
}

function parseIdrSuspensionEndDate(value) {
  const text = String(value ?? "").trim().replace(/[–—]/g, "-");
  if (!text) return null;

  const sharedMonthRange =
    /^([a-z]+)\s+\d{1,2}\s*-\s*(\d{1,2}),?\s*(\d{4})$/i.exec(text);
  if (sharedMonthRange) {
    const monthIndex = DASHBOARD_MONTH_NAMES.findIndex((month) =>
      month.startsWith(sharedMonthRange[1].slice(0, 3).toLowerCase())
    );
    if (monthIndex >= 0) {
      return createUtcDate(
        Number(sharedMonthRange[3]),
        monthIndex + 1,
        Number(sharedMonthRange[2]),
      );
    }
  }

  const isoDates = text.match(/\b\d{4}[-/.]\d{1,2}[-/.]\d{1,2}\b/g) || [];
  if (isoDates.length > 1) {
    const lastDate = isoDates[isoDates.length - 1];
    return parseDashboardDate(lastDate, lastDate);
  }
  const namedDates = text.match(/\b[a-z]+\s+\d{1,2},?\s+\d{4}\b/gi) || [];
  if (namedDates.length > 1) {
    const lastDate = namedDates[namedDates.length - 1];
    return parseDashboardDate(lastDate, lastDate);
  }
  return parseDashboardDate(value, value);
}

function renderIdrDashboardSummaries() {
  const rows = filteredRows();
  const areaIndex = getIdrSummaryAreaColumnIndex();
  const caseIndex = getIdrSummaryColumnIndex(["INFRACTIONS"]);
  const remarksIndex = getIdrSummaryColumnIndex(["REMARKS"]);
  const missingHeaders = [
    ["AREA", areaIndex],
    ["INFRACTIONS", caseIndex],
    ["REMARKS", remarksIndex],
  ].filter(([, index]) => index < 0).map(([label]) => label);
  els.idrDashboardSummaryNotice.textContent = missingHeaders.length
    ? `Could not build IDR summaries because these columns are missing: ${missingHeaders.join(", ")}.`
    : "";
  els.idrDashboardSummaryNotice.classList.toggle(
    "hidden",
    !missingHeaders.length,
  );

  const areaGroups = new Map();
  rows.forEach((sourceRow) => {
    const area = getIdrSummaryGroup(
      areaIndex < 0 ? "" : sourceRow[areaIndex],
      "UNSPECIFIED",
    );
    let group = areaGroups.get(area.key);
    if (!group) {
      group = createIdrSummaryAggregate(area.label, area.key);
      areaGroups.set(area.key, group);
    }
    incrementIdrSummaryAggregate(
      group,
      remarksIndex < 0 ? "" : sourceRow[remarksIndex],
    );
  });

  const previousArea = els.idrSummaryAreaFilter.value;
  const allAreasOption = document.createElement("option");
  allAreasOption.value = "__ALL_AREAS__";
  allAreasOption.textContent = "ALL";
  els.idrSummaryAreaFilter.replaceChildren(allAreasOption);
  areaGroups.forEach((group) => {
    const option = document.createElement("option");
    option.value = group.key;
    option.textContent = group.label;
    els.idrSummaryAreaFilter.appendChild(option);
  });
  const selectedArea = areaGroups.has(previousArea)
    ? previousArea
    : "__ALL_AREAS__";
  els.idrSummaryAreaFilter.value = selectedArea;

  const caseGroups = new Map();
  rows.forEach((sourceRow) => {
    const area = getIdrSummaryGroup(
      areaIndex < 0 ? "" : sourceRow[areaIndex],
      "UNSPECIFIED",
    );
    if (selectedArea !== "__ALL_AREAS__" && area.key !== selectedArea) return;

    const caseValue = getIdrSummaryGroup(
      caseIndex < 0 ? "" : sourceRow[caseIndex],
      "UNSPECIFIED",
    );
    let group = caseGroups.get(caseValue.key);
    if (!group) {
      group = createIdrSummaryAggregate(caseValue.label, caseValue.key);
      caseGroups.set(caseValue.key, group);
    }
    incrementIdrSummaryAggregate(
      group,
      remarksIndex < 0 ? "" : sourceRow[remarksIndex],
    );
  });

  const caseOrder = new Map(
    IDR_DROPDOWN_OPTIONS.infractions.map((value, index) => [
      normalizeIdrSummaryText(value),
      index,
    ]),
  );
  const sortedCaseGroups = [...caseGroups.values()].sort((first, second) => {
    const firstOrder = caseOrder.get(first.key);
    const secondOrder = caseOrder.get(second.key);
    if (firstOrder !== undefined || secondOrder !== undefined) {
      if (firstOrder === undefined) return 1;
      if (secondOrder === undefined) return -1;
      return firstOrder - secondOrder;
    }
    return first.label.localeCompare(second.label, undefined, {
      sensitivity: "base",
    });
  });
  renderIdrSummaryAggregateTable(
    els.idrCaseSummaryTable,
    els.idrCaseSummaryBody,
    sortedCaseGroups,
    "No case records for this area.",
  );
  renderIdrSummaryAggregateTable(
    els.idrAreaSummaryTable,
    els.idrAreaSummaryBody,
    [...areaGroups.values()],
    "No IDR area records.",
  );
}

function getIdrSummaryAreaColumnIndex() {
  return getIdrSummaryColumnIndex([
    "AREA",
    "AREA ASSIGNMENT",
    "AREA ASSIGNMENT/SECTION",
    "SECTION",
    "SECTION-BLDG",
    "SECTION/BLDG",
  ]);
}

function getIdrSummaryRowsForArea(rows) {
  const selectedArea = els.idrSummaryAreaFilter.value;
  if (!selectedArea || selectedArea === "__ALL_AREAS__") return rows;
  const areaIndex = getIdrSummaryAreaColumnIndex();
  if (areaIndex < 0) return [];
  return rows.filter((sourceRow) =>
    getIdrSummaryGroup(sourceRow[areaIndex], "UNSPECIFIED").key ===
      selectedArea
  );
}

function getIdrSummaryColumnIndex(aliases) {
  return aliases
    .map((alias) =>
      state.headers.findIndex((header) =>
        normalizeHeader(header) === normalizeHeader(alias)
      )
    )
    .find((index) => index >= 0) ?? -1;
}

function normalizeIdrSummaryText(value) {
  return String(value ?? "").trim().replace(/\s+/g, " ").toUpperCase();
}

function getIdrSummaryGroup(value, blankLabel) {
  const label = String(value ?? "").trim().replace(/\s+/g, " ") || blankLabel;
  return { key: normalizeIdrSummaryText(label), label };
}

function createIdrSummaryAggregate(label, key) {
  return {
    label,
    key,
    counts: new Map(IDR_SUMMARY_STATUS_COLUMNS.map(({ key: statusKey }) => [
      statusKey,
      0,
    ])),
    overall: 0,
  };
}

function incrementIdrSummaryAggregate(group, remarks) {
  group.overall += 1;
  const statusKey = normalizeHeader(remarks);
  if (group.counts.has(statusKey)) {
    group.counts.set(statusKey, group.counts.get(statusKey) + 1);
  }
}

function renderIdrSummaryAggregateTable(table, bodyElement, groups, emptyMessage) {
  const totals = createIdrSummaryAggregate("", "");
  groups.forEach((group) => {
    totals.overall += group.overall;
    IDR_SUMMARY_STATUS_COLUMNS.forEach(({ key }) => {
      totals.counts.set(
        key,
        totals.counts.get(key) + group.counts.get(key),
      );
    });
  });
  table.querySelectorAll("[data-idr-total]").forEach((cell) => {
    const key = cell.dataset.idrTotal;
    cell.textContent = key === "overall"
      ? String(totals.overall)
      : String(totals.counts.get(key) || 0);
  });

  if (!groups.length) {
    const row = document.createElement("tr");
    const cell = document.createElement("td");
    cell.colSpan = IDR_SUMMARY_STATUS_COLUMNS.length + 2;
    cell.textContent = emptyMessage;
    row.appendChild(cell);
    bodyElement.replaceChildren(row);
    return;
  }

  const body = document.createDocumentFragment();
  groups.forEach((group) => {
    const row = document.createElement("tr");
    const label = document.createElement("td");
    label.textContent = group.label;
    row.appendChild(label);
    IDR_SUMMARY_STATUS_COLUMNS.forEach(({ key }) => {
      const cell = document.createElement("td");
      const count = group.counts.get(key);
      cell.textContent = count ? String(count) : "";
      row.appendChild(cell);
    });
    const overall = document.createElement("td");
    overall.textContent = String(group.overall);
    row.appendChild(overall);
    body.appendChild(row);
  });
  bodyElement.replaceChildren(body);
}

function renderMomWeeklySummary(rows, resetFilters = false) {
  els.momWeeklySummaryFilters.classList.remove("hidden");
  const dateIndex = getMomDateColumnIndex();
  const statusIndex = getMomEditableColumnIndexes()?.[5] ?? -1;
  const rowGroups = getMomRowGroups();
  const getEffectiveMomWeek = (row) => {
    const rowIndex = getStateRowIndex(row);
    const directDate = getMomDateForRow(row, rowIndex, dateIndex);
    if (directDate) return directDate;
    const group = rowGroups.get(rowIndex);
    if (!group) return "";
    return getMomDateForRow(
      state.rows[group.startRowIndex] || [],
      group.startRowIndex,
      dateIndex,
    );
  };
  const weekOptions = els.momWeekFilter.options;
  if (
    resetFilters ||
    els.momWeeklySummaryWeekFilter.options.length <= 1
  ) {
    const selectedWeek = els.momWeekFilter.value;
    els.momWeeklySummaryWeekFilter.replaceChildren();
    const allOption = document.createElement("option");
    allOption.value = "";
    allOption.textContent = "All weeks";
    els.momWeeklySummaryWeekFilter.appendChild(allOption);
    Array.from(weekOptions).slice(1).forEach((option) => {
      els.momWeeklySummaryWeekFilter.appendChild(
        new Option(option.textContent, option.value),
      );
    });
    els.momWeeklySummaryWeekFilter.value = selectedWeek;
  }
  if (resetFilters) {
    els.momWeeklySummaryStatusFilter.value = "";
  }
  const selectedWeek = els.momWeeklySummaryWeekFilter.value;
  if (selectedWeek && dateIndex >= 0) {
    rows = rows.filter((row) => {
      return getEffectiveMomWeek(row) === selectedWeek;
    });
  }
  const weekRows = rows;

  const statusOptions = new Set();
  if (statusIndex >= 0) {
    rows.forEach((row) => {
      const status = String(row[statusIndex] ?? "").trim().toUpperCase();
      if (["PENDING", "ONGOING", "DONE"].includes(status)) {
        statusOptions.add(status);
      } else if (status) {
        statusOptions.add("NO STATUS");
      } else {
        statusOptions.add("NO STATUS");
      }
    });
  }
  const previousStatus = els.momWeeklySummaryStatusFilter.value;
  els.momWeeklySummaryStatusFilter.replaceChildren();
  els.momWeeklySummaryStatusFilter.appendChild(
    new Option("All statuses", ""),
  );
  ["PENDING", "ONGOING", "DONE", "NO STATUS"].forEach((status) => {
    if (!statusOptions.has(status)) return;
    els.momWeeklySummaryStatusFilter.appendChild(
      new Option(
        status === "NO STATUS" ? "No Status" : status[0] + status.slice(1).toLowerCase(),
        status,
      ),
    );
  });
  if (statusOptions.has(previousStatus) || previousStatus === "") {
    els.momWeeklySummaryStatusFilter.value = previousStatus;
  } else {
    els.momWeeklySummaryStatusFilter.value = "";
  }

  const selectedStatus = els.momWeeklySummaryStatusFilter.value;
  if (selectedStatus && statusIndex >= 0) {
    rows = rows.filter((row) => {
      const status = String(row[statusIndex] ?? "").trim().toUpperCase();
      return selectedStatus === "NO STATUS"
        ? !["PENDING", "ONGOING", "DONE"].includes(status)
        : status === selectedStatus;
    });
  }
  const selectedOption = els.momWeeklySummaryWeekFilter.selectedOptions[0];
  const hasSelectedWeek = Boolean(selectedWeek);
  const weekLabel = hasSelectedWeek
    ? selectedOption?.textContent.trim() || "SELECTED WEEK"
    : "ALL WEEKS";
  const metrics = getMomSummaryMetrics(weekRows);
  const detailMetrics = getMomSummaryMetrics(rows);
  const headcount = countDashboardHeadcount(weekRows);
  els.summaryReportDialog.classList.add("mom-weekly-summary-dialog");
  els.summaryReportPanel.setAttribute(
    "aria-label",
    `M.O.M. weekly summary for ${weekLabel}`,
  );
  els.summaryReportDialogTitle.textContent =
    `M.O.M. WEEKLY SUMMARY - ${weekLabel.toUpperCase()}`;
  els.summaryReportLegendTitle.textContent = "WEEKLY TOTALS";
  els.momWeeklySummaryChartPanel.classList.remove("hidden");
  els.summaryReportHead.replaceChildren();
  els.summaryReportBody.replaceChildren();
  els.summaryReportLegend.replaceChildren();
  els.summaryReportLegend.classList.add("mom-weekly-summary-metrics");
  els.summaryReportNotice.textContent = "";
  els.summaryReportNotice.classList.add("hidden");

  const reportMetrics = [
    ["Total concerns", metrics.total],
    [
      "Pending",
      `${metrics.counts.pending} (${metrics.pendingPercent}%)`,
    ],
    [
      "Ongoing",
      `${metrics.counts.ongoing} (${metrics.ongoingPercent}%)`,
    ],
    ["Done", metrics.counts.done],
    ["Accomplishment", `${metrics.accomplishment}%`],
    ["Total HC", headcount === null ? "—" : headcount],
  ];
  reportMetrics.forEach(([label, value]) => {
    const item = document.createElement("div");
    item.className = "summary-report-legend-item mom-weekly-summary-metric";
    const metricLabel = document.createElement("span");
    metricLabel.textContent = label;
    const metricValue = document.createElement("strong");
    metricValue.textContent = String(value);
    item.append(metricLabel, metricValue);
    els.summaryReportLegend.appendChild(item);
  });

  const categorizedTotal = metrics.counts.pending + metrics.counts.ongoing +
    metrics.counts.done;
  const momStatusColors = new Map([
    ["PENDING", "#f59e0b"],
    ["ONGOING", "#315dc5"],
    ["DONE", "#15803d"],
    ["NO STATUS", "#94a3b8"],
  ]);
  render3dPieChart(
    els.momWeeklySummaryChart,
    els.momWeeklySummaryChartLegend,
    [
      { label: "PENDING", value: metrics.counts.pending },
      { label: "ONGOING", value: metrics.counts.ongoing },
      { label: "DONE", value: metrics.counts.done },
      { label: "NO STATUS", value: Math.max(0, metrics.total - categorizedTotal) },
    ],
    momStatusColors,
    "NO WEEKLY CONCERNS",
    `Three-dimensional pie chart of weekly concern statuses, total ${metrics.total}`,
    undefined,
    true,
    selectedStatus,
  );

  MOM_EDITABLE_HEADERS.forEach((header) => {
    const cell = document.createElement("th");
    cell.textContent = header;
    els.summaryReportHead.appendChild(cell);
  });

  if (!metrics.indexes) {
    els.summaryReportNotice.textContent =
      "Required M.O.M. columns are missing; the weekly details cannot be displayed.";
    els.summaryReportNotice.classList.remove("hidden");
    const row = document.createElement("tr");
    const cell = document.createElement("td");
    cell.colSpan = MOM_EDITABLE_HEADERS.length;
    cell.textContent = "Required M.O.M. columns were not found.";
    row.appendChild(cell);
    els.summaryReportBody.appendChild(row);
    return;
  }

  if (!detailMetrics.concerns.length) {
    const row = document.createElement("tr");
    const cell = document.createElement("td");
    cell.colSpan = MOM_EDITABLE_HEADERS.length;
    cell.textContent = "No concerns for this week.";
    row.appendChild(cell);
    els.summaryReportBody.appendChild(row);
    return;
  }

  const summaryRowGroups = getMomRowGroups();
  detailMetrics.concerns.forEach((concernRow) => {
    const row = document.createElement("tr");
    const rowIndex = getStateRowIndex(concernRow);
    const dateValue = String(concernRow[metrics.indexes[0]] ?? "").trim() ||
      summaryRowGroups.get(rowIndex)?.value ||
      weekLabel;
    const values = metrics.indexes.map((columnIndex) =>
      String(concernRow[columnIndex] ?? "").trim() || "—"
    );
    values[0] = hasSelectedWeek ? weekLabel : dateValue;
    values.forEach((value) => {
      const cell = document.createElement("td");
      cell.textContent = value;
      row.appendChild(cell);
    });
    els.summaryReportBody.appendChild(row);
  });
}

function renderSummaryReport(rows) {
  els.summaryReportDialog.classList.remove("mom-weekly-summary-dialog");
  els.momWeeklySummaryChartPanel.classList.add("hidden");
  els.momWeeklySummaryFilters.classList.add("hidden");
  els.summaryReportPanel.setAttribute("aria-label", "Attendance summary report");
  els.summaryReportDialogTitle.textContent = "SUMMARY REPORT";
  els.summaryReportLegendTitle.textContent = "Legend";
  els.summaryReportLegend.classList.remove("mom-weekly-summary-metrics");
  els.summaryReportHead.replaceChildren();
  els.summaryReportBody.replaceChildren();
  els.summaryReportLegend.replaceChildren();

  let notice = state.reportsClientRequiredNotice;
  const setNotice = () => {
    els.summaryReportNotice.textContent = notice;
    els.summaryReportNotice.classList.toggle("hidden", !notice);
  };
  const areaIndex = getAreaAssignmentColumnIndex();
  const shiftIndex = findMemberReportColumnIndex(state.headers, ["SHIFT"]);
  REPORT_STATUS_LEGEND.forEach(({ label, code }) => {
    const item = document.createElement("div");
    item.className = "summary-report-legend-item";
    const description = document.createElement("span");
    description.textContent = label;
    const abbreviation = document.createElement("strong");
    abbreviation.textContent = code;
    item.append(description, abbreviation);
    els.summaryReportLegend.appendChild(item);
  });

  const shiftNames = new Set(ATTENDANCE_SHIFT_OPTIONS);
  state.rows.forEach((row) => {
    const shift = String(row[shiftIndex] ?? "").trim().toUpperCase() ||
      "UNASSIGNED";
    shiftNames.add(shift);
  });
  const shifts = [...shiftNames].sort((first, second) => {
    const rank = (shift) => {
      const standardRank = ATTENDANCE_SHIFT_OPTIONS.indexOf(shift);
      return standardRank >= 0 ? standardRank : ATTENDANCE_SHIFT_OPTIONS.length;
    };
    return rank(first) - rank(second) || first.localeCompare(second);
  });
  const columnCount = shifts.length + REPORT_STATUS_LEGEND.length + 3;
  const firstHeaderRow = document.createElement("tr");
  const addHeaderCell = (row, label, options = {}) => {
    const cell = document.createElement("th");
    cell.textContent = label;
    if (options.colSpan) cell.colSpan = options.colSpan;
    if (options.rowSpan) cell.rowSpan = options.rowSpan;
    if (options.title) cell.title = options.title;
    row.appendChild(cell);
  };
  addHeaderCell(firstHeaderRow, "AREA ASSIGNMENT/SECTION", { rowSpan: 2 });
  addHeaderCell(firstHeaderRow, "CLIENT REQUIRED", {
    rowSpan: 2,
    title: 'Client requirement loaded from the "SUMMARY" tab',
  });
  addHeaderCell(firstHeaderRow, "TOTAL PER SHIFT", {
    colSpan: shifts.length,
    title: "Total attendance status entries for each shift in the selected date range",
  });
  addHeaderCell(firstHeaderRow, "STATUS COUNTS", {
    colSpan: REPORT_STATUS_LEGEND.length,
  });
  addHeaderCell(firstHeaderRow, "GRAND TOTAL", { rowSpan: 2 });
  els.summaryReportHead.appendChild(firstHeaderRow);

  const secondHeaderRow = document.createElement("tr");
  shifts.forEach((shift) => addHeaderCell(secondHeaderRow, shift));
  REPORT_STATUS_LEGEND.forEach(({ label, code }) =>
    addHeaderCell(secondHeaderRow, code, { title: label })
  );
  els.summaryReportHead.appendChild(secondHeaderRow);

  if (areaIndex < 0 || shiftIndex < 0) {
    const row = document.createElement("tr");
    const cell = document.createElement("td");
    cell.colSpan = columnCount;
    cell.textContent = areaIndex < 0
      ? "AREA ASSIGNMENT/SECTION column not found."
      : "SHIFT column not found.";
    row.appendChild(cell);
    els.summaryReportBody.appendChild(row);
    setNotice();
    return;
  }

  const dateColumns = getSelectedReportsDateColumns();
  const groups = new Map();
  const shiftTotals = new Map(shifts.map((shift) => [shift, 0]));
  const statusByValue = new Map(REPORT_STATUS_LEGEND.map(({ code }) => [
    code.replace(/\s+/g, " ").toUpperCase(),
    code,
  ]));
  const grandTotals = new Map(
    REPORT_STATUS_LEGEND.map(({ code }) => [code, 0]),
  );
  rows.forEach((row) => {
    const area = String(row[areaIndex] ?? "").trim() || "Unassigned";
    const shift = String(row[shiftIndex] ?? "").trim().toUpperCase() || "Unassigned";
    const groupKey = normalizeAreaAssignment(area);
    let group = groups.get(groupKey);
    if (!group) {
      group = {
        area,
        shiftTotals: new Map(shifts.map((name) => [name, 0])),
        counts: new Map(REPORT_STATUS_LEGEND.map(({ code }) => [code, 0])),
      };
      groups.set(groupKey, group);
    }
    dateColumns.forEach(({ index }) => {
      const value = String(row[index] ?? "").trim().replace(/\s+/g, " ").toUpperCase();
      const code = statusByValue.get(value);
      if (!code) return;
      group.counts.set(code, group.counts.get(code) + 1);
      grandTotals.set(code, grandTotals.get(code) + 1);
      if (group.shiftTotals.has(shift)) {
        group.shiftTotals.set(shift, group.shiftTotals.get(shift) + 1);
        shiftTotals.set(shift, shiftTotals.get(shift) + 1);
      }
    });
  });

  const sortedGroups = [...groups.values()].sort((first, second) => {
    return first.area.localeCompare(
      second.area,
      undefined,
      { sensitivity: "base" },
    );
  });
  const appendSummaryRow = (values, className = "") => {
    const row = document.createElement("tr");
    if (className) row.className = className;
    values.forEach((value) => {
      const cell = document.createElement("td");
      cell.textContent = String(value);
      row.appendChild(cell);
    });
    els.summaryReportBody.appendChild(row);
  };
  let clientRequiredTotal = 0;
  let canShowClientRequiredTotal = sortedGroups.length > 0;
  const missingClientRequiredAreas = [];
  sortedGroups.forEach((group) => {
    const counts = REPORT_STATUS_LEGEND.map(({ code }) => group.counts.get(code));
    const clientRequired = state.reportsClientRequiredByArea.get(
      normalizeAreaAssignment(group.area),
    );
    if (clientRequired === undefined) {
      canShowClientRequiredTotal = false;
      missingClientRequiredAreas.push(group.area);
    } else {
      const numericValue = Number(clientRequired.replace(/,/g, ""));
      if (clientRequired.trim() && Number.isFinite(numericValue)) {
        clientRequiredTotal += numericValue;
      } else {
        canShowClientRequiredTotal = false;
      }
    }
    appendSummaryRow([
      group.area,
      clientRequired ?? "—",
      ...shifts.map((shift) => group.shiftTotals.get(shift)),
      ...counts,
      counts.reduce((total, count) => total + count, 0),
    ]);
  });
  if (!notice && missingClientRequiredAreas.length) {
    const listedAreas = missingClientRequiredAreas.slice(0, 5).join(", ");
    const additionalCount = missingClientRequiredAreas.length - 5;
    notice = `No CLIENT REQUIRED value found on the SUMMARY tab for: ${listedAreas}${
      additionalCount > 0 ? ` and ${additionalCount} more` : ""
    }.`;
  }
  setNotice();

  const totals = REPORT_STATUS_LEGEND.map(({ code }) => grandTotals.get(code));
  appendSummaryRow(
    [
      "GRAND TOTAL",
      canShowClientRequiredTotal ? clientRequiredTotal : "—",
      ...shifts.map((shift) => shiftTotals.get(shift)),
      ...totals,
      totals.reduce((sum, count) => sum + count, 0),
    ],
    "summary-report-grand-total",
  );
}

async function saveAttendanceCell(
  editor,
  empCode,
  columnIndex,
  dateLabel,
  attendanceDate = "",
  attendanceField = "astat",
) {
  const value = ["shift", "astat"].includes(attendanceField)
    ? editor.value.trim().toUpperCase()
    : editor.value.trim().toUpperCase();
  const previousValue = editor.dataset.savedValue ?? "";
  if (value === previousValue) return;

  if (state.savingTardinessBackup) {
    editor.value = previousValue;
    toast("Wait for the current backup to finish before editing Attendance.");
    return;
  }
  if (!empCode) {
    editor.value = previousValue;
    toast("This employee has no EMPCODE. The attendance value was not saved.");
    return;
  }

  const spreadsheetId = state.spreadsheetId;
  const sheetName = state.sheetName;
  const cell = editor.closest("td");
  const empCodeIndex = getAttendanceMasterlistColumns()
    .find((column) => column.label === "EMPCODE")?.index ?? -1;
  const matchingRows = state.rows.filter((row) =>
    String(row[empCodeIndex] ?? "").trim().toUpperCase() ===
      empCode.toUpperCase()
  );
  const matchingIndex = matchingRows.length === 1
    ? getStateRowIndex(matchingRows[0])
    : -1;
  const rowNumber = matchingIndex >= 0
    ? state.rowNumbers[matchingIndex]
    : undefined;
  state.attendanceCellSaveCount += 1;
  updateCrudControls();
  editor.disabled = true;
  if (cell) cell.dataset.saveState = "saving";
  try {
    const result = await api("attendanceCellUpdate", {
      sheetName,
      empCode,
      columnIndex,
      value,
      attendanceDate,
      field: attendanceField,
      rowNumber,
      empCodeColumnIndex: empCodeIndex,
    }, {
      onQueued: () => {
        if (cell) cell.dataset.saveState = "queued";
      },
    });
    if (
      state.spreadsheetId === spreadsheetId &&
      state.sheetName === sheetName
    ) {
      if (result?.createdDateHeader) {
        const dateStartColumnIndex = Number.isInteger(
            result.dateStartColumnIndex,
          )
          ? result.dateStartColumnIndex
          : columnIndex;
        state.headers[dateStartColumnIndex] = dateLabel;
        const headerRow = state.rawRows[state.headerRowNumber - 1];
        if (headerRow) headerRow[dateStartColumnIndex] = dateLabel;
        const subheaderRow = state.rawRows[state.headerRowNumber];
        if (subheaderRow) {
          getAttendanceDateFields().forEach(({ label, offset }) => {
            subheaderRow[dateStartColumnIndex + offset] = label;
          });
        }
      }
      if (
        matchingIndex >= 0 &&
        state.rowNumbers[matchingIndex] === result?.rowNumber
      ) {
        matchingRows[0][columnIndex] = value;
        const rawRow = state.rawRows[result.rowNumber - 1];
        if (rawRow) rawRow[columnIndex] = value;
      } else {
        await loadSheetData();
      }
    }
    editor.dataset.savedValue = value;
    if (cell) cell.dataset.saveState = "saved";
    window.setTimeout(() => {
      if (cell?.dataset.saveState === "saved") delete cell.dataset.saveState;
    }, 1200);
    if (attendanceField === "astat") scheduleAbsentMonitoringSync();
  } catch (error) {
    editor.value = previousValue;
    if (cell) delete cell.dataset.saveState;
    toast(
      error.message ||
    `Could not save ${attendanceField} for ${dateLabel || "this row"}.`,
    );
  } finally {
    state.attendanceCellSaveCount = Math.max(
      0,
      state.attendanceCellSaveCount - 1,
    );
    editor.disabled = false;
    updateCrudControls();
  }
}

function findMemberReportColumnIndex(headers, aliases) {
  const normalizedAliases = new Set(aliases.map(normalizeHeader));
  return headers.findIndex((header) =>
    normalizedAliases.has(normalizeHeader(header))
  );
}

function getMemberReportDate(row, rowIndex, dateColumnIndex) {
  if (dateColumnIndex < 0) return null;
  const rawRow = state.rawRows[state.rowNumbers[rowIndex] - 1] || [];
  return parseDashboardDate(row[dateColumnIndex], rawRow[dateColumnIndex]);
}

function getMemberReportRows(status, dateColumnIndex, monthSelect, yearSelect) {
  const month = Number(monthSelect.value) || 0;
  const year = Number(yearSelect.value) || 0;
  return state.rows.flatMap((row, index) => {
    if (
      String(row[MASTERLIST_STATUS_COLUMN_INDEX] ?? "").trim().toUpperCase() !==
        status
    ) return [];
    if (!month && !year) return [{ row, index }];
    const date = getMemberReportDate(row, index, dateColumnIndex);
    if (!date) return [];
    if (month && date.getUTCMonth() + 1 !== month) return [];
    if (year && date.getUTCFullYear() !== year) return [];
    return [{ row, index }];
  });
}

function updateMemberReportYearOptions(select, status, dateColumnIndex) {
  const previousValue = select.value;
  const years = [...new Set(state.rows.flatMap((row, index) => {
    if (
      String(row[MASTERLIST_STATUS_COLUMN_INDEX] ?? "").trim().toUpperCase() !==
        status
    ) return [];
    const date = getMemberReportDate(row, index, dateColumnIndex);
    return date ? [date.getUTCFullYear()] : [];
  }))].sort((a, b) => a - b);

  select.replaceChildren(new Option("All years", ""));
  years.forEach((year) => select.add(new Option(String(year), String(year))));
  select.value = years.includes(Number(previousValue)) ? previousValue : "";
}

function getMemberReportReasonData() {
  const separatedTable = state.memberReportSeparatedTable;
  const separatedCodeIndex = separatedTable
    ? findMemberReportColumnIndex(separatedTable.headers, [
      "EMPCODE",
      "EMPLOYEE CODE",
      "EMP CODE",
    ])
    : -1;
  const reasonIndex = separatedTable
    ? findMemberReportColumnIndex(separatedTable.headers, [
      "REASON OF SEPARATION",
    ])
    : -1;
  const reasonsByEmployeeCode = new Map();
  if (separatedTable && separatedCodeIndex >= 0 && reasonIndex >= 0) {
    separatedTable.rows.forEach((row) => {
      const employeeCode = String(row[separatedCodeIndex] ?? "")
        .trim()
        .toUpperCase();
      const reason = String(row[reasonIndex] ?? "").trim();
      if (employeeCode && reason && !reasonsByEmployeeCode.has(employeeCode)) {
        reasonsByEmployeeCode.set(employeeCode, reason);
      }
    });
  }
  return {
    separatedCodeIndex,
    reasonIndex,
    reasonsByEmployeeCode,
  };
}

function renderMemberReportRows(tbody, rows, emptyMessage) {
  tbody.replaceChildren();
  if (!rows.length) {
    const tr = document.createElement("tr");
    const td = document.createElement("td");
    td.colSpan = tbody.closest("table").tHead.rows[0].cells.length;
    td.textContent = emptyMessage;
    tr.appendChild(td);
    tbody.appendChild(tr);
    return;
  }

  const fragment = document.createDocumentFragment();
  rows.forEach((values) => {
    const tr = document.createElement("tr");
    values.forEach((value) => {
      const td = document.createElement("td");
      td.textContent = String(value ?? "");
      tr.appendChild(td);
    });
    fragment.appendChild(tr);
  });
  tbody.replaceChildren(fragment);
}

function renderMemberReport() {
  const areaIndex = findMemberReportColumnIndex(state.headers, [
    "AREA",
    "AREA ASSIGNMENT/SECTION",
    "AREA ASSIGNMENT",
    "SECTION",
  ]);
  const hireDateIndex = findMemberReportColumnIndex(state.headers, [
    "DATE HIRED",
    "DATE OF HIRE",
    "HIRING DATE",
  ]);
  const lastDayIndex = findMemberReportColumnIndex(state.headers, [
    "LAST DAY",
  ]);
  const employeeCodeIndex = findMemberReportColumnIndex(state.headers, [
    "EMPCODE",
    "EMPLOYEE CODE",
    "EMP CODE",
  ]);
  const fullNameIndex = findMemberReportColumnIndex(state.headers, [
    "FULL NAME",
    "EMPLOYEE NAME",
    "NAME",
  ]);
  const warnings = state.memberReportNotice ? [state.memberReportNotice] : [];

  if (areaIndex < 0) {
    warnings.push(`The "${state.sheetName}" tab needs an AREA column.`);
    els.activeMemberTotalHC.textContent = "0";
    els.inactiveMemberTotalHC.textContent = "0";
    renderMemberReportRows(
      els.activeMemberReportBody,
      [],
      "AREA column not found.",
    );
    renderMemberReportRows(
      els.inactiveMemberReportBody,
      [],
      "AREA column not found.",
    );
    els.memberReportNotice.textContent = [...new Set(warnings)].join(" ");
    els.memberReportNotice.classList.remove("hidden");
    return;
  }
  if (state.headers.length <= MASTERLIST_STATUS_COLUMN_INDEX) {
    warnings.push(`The status column AQ was not found on "${state.sheetName}".`);
  }
  if (hireDateIndex < 0) warnings.push("The DATE HIRED column is required for the active member filters.");
  if (lastDayIndex < 0) warnings.push("The LAST DAY column is required for the inactive member filters.");

  updateMemberReportYearOptions(
    els.activeMemberYear,
    "ACTIVE",
    hireDateIndex,
  );
  updateMemberReportYearOptions(
    els.inactiveMemberYear,
    "SEPARATED",
    lastDayIndex,
  );

  const activeRows = getMemberReportRows(
    "ACTIVE",
    hireDateIndex,
    els.activeMemberMonth,
    els.activeMemberYear,
  );
  els.activeMemberTotalHC.textContent = String(activeRows.length);
  const activeGroups = new Map();
  activeRows.forEach(({ row }) => {
    const area = String(row[areaIndex] ?? "").trim() || "No area recorded";
    activeGroups.set(area, (activeGroups.get(area) || 0) + 1);
  });
  const activeOutput = [...activeGroups.entries()]
    .sort(([areaA], [areaB]) => areaA.localeCompare(areaB));
  renderMemberReportRows(
    els.activeMemberReportBody,
    activeOutput,
    "No active members match this filter.",
  );

  const separatedTable = state.memberReportSeparatedTable;
  const {
    separatedCodeIndex,
    reasonIndex,
    reasonsByEmployeeCode,
  } = getMemberReportReasonData();
  if (employeeCodeIndex < 0) {
    warnings.push("The EMPCODE column is required to match inactive members with SEPARATED* reasons.");
  }
  if (
    separatedTable &&
    (separatedCodeIndex < 0 || reasonIndex < 0)
  ) {
    warnings.push('The "SEPARATED*" tab needs EMPCODE and REASON OF SEPARATION columns.');
  }

  const inactiveRows = getMemberReportRows(
    "SEPARATED",
    lastDayIndex,
    els.inactiveMemberMonth,
    els.inactiveMemberYear,
  );
  els.inactiveMemberTotalHC.textContent = String(inactiveRows.length);
  let missingReasonCount = 0;
  const missingReasonEmployees = [];
  const inactiveGroups = new Map();
  inactiveRows.forEach(({ row }) => {
    const area = String(row[areaIndex] ?? "").trim() || "No area recorded";
    const employeeCode = String(row[employeeCodeIndex] ?? "").trim().toUpperCase();
    const reason = reasonsByEmployeeCode.get(employeeCode) || "Reason not found";
    if (reason === "Reason not found") {
      missingReasonCount += 1;
      const fullName = String(row[fullNameIndex] ?? "").trim();
      missingReasonEmployees.push(
        `${employeeCode || "EMPCODE MISSING"} (${fullName || "FULL NAME MISSING"})`,
      );
    }
    const key = JSON.stringify([area, reason]);
    const group = inactiveGroups.get(key);
    if (group) group.count += 1;
    else inactiveGroups.set(key, { area, reason, count: 1 });
  });
  if (missingReasonCount) {
    warnings.push(
      `${missingReasonCount} inactive member(s) have no matching reason in SEPARATED*: ${missingReasonEmployees.join("; ")}.`,
    );
  }
  const inactiveOutput = [...inactiveGroups.values()]
    .sort((groupA, groupB) =>
      groupA.area.localeCompare(groupB.area) ||
      groupA.reason.localeCompare(groupB.reason)
    )
    .map(({ area, reason, count }) => [area, count, reason]);
  renderMemberReportRows(
    els.inactiveMemberReportBody,
    inactiveOutput,
    "No inactive members match this filter.",
  );

  els.memberReportNotice.textContent = [...new Set(warnings)].join(" ");
  els.memberReportNotice.classList.toggle("hidden", warnings.length === 0);
}

function renderMasterlistAttrition() {
  const lastDayIndex = findMemberReportColumnIndex(state.headers, ["LAST DAY"]);
  const employeeCodeIndex = findMemberReportColumnIndex(state.headers, [
    "EMPCODE",
    "EMPLOYEE CODE",
    "EMP CODE",
  ]);
  const fullNameIndex = findMemberReportColumnIndex(state.headers, [
    "FULL NAME",
    "EMPLOYEE NAME",
    "NAME",
  ]);
  const areaIndex = findMemberReportColumnIndex(state.headers, [
    "AREA",
    "AREA ASSIGNMENT/SECTION",
    "AREA ASSIGNMENT",
    "SECTION",
  ]);
  const positionIndex = findMemberReportColumnIndex(state.headers, ["POSITION"]);
  const warnings = state.memberReportNotice ? [state.memberReportNotice] : [];
  if (lastDayIndex < 0) {
    warnings.push("The LAST DAY column is required for the attrition date filters.");
  }
  if (employeeCodeIndex < 0) {
    warnings.push("The EMPCODE column is required to match separation reasons.");
  }
  if (state.headers.length <= MASTERLIST_STATUS_COLUMN_INDEX) {
    warnings.push(`The status column AQ was not found on "${state.sheetName}".`);
  }

  const {
    separatedCodeIndex,
    reasonIndex,
    reasonsByEmployeeCode,
  } = getMemberReportReasonData();
  const separatedTable = state.memberReportSeparatedTable;
  if (
    separatedTable &&
    (separatedCodeIndex < 0 || reasonIndex < 0)
  ) {
    warnings.push('The "SEPARATED*" tab needs EMPCODE and REASON OF SEPARATION columns.');
  }

  updateMemberReportYearOptions(
    els.masterlistAttritionYear,
    "SEPARATED",
    lastDayIndex,
  );
  const fromDate = parseDashboardDate(els.masterlistAttritionFromDate.value);
  const toDate = parseDashboardDate(els.masterlistAttritionToDate.value);
  const invalidDateRange = fromDate && toDate && fromDate > toDate;
  if (invalidDateRange) {
    warnings.push("The From date must be on or before the To date.");
  }

  const monthOrYearSelected =
    Boolean(els.masterlistAttritionMonth.value) ||
    Boolean(els.masterlistAttritionYear.value);
  const dateFilteredRows = invalidDateRange
    ? []
    : getMemberReportRows(
      "SEPARATED",
      lastDayIndex,
      els.masterlistAttritionMonth,
      els.masterlistAttritionYear,
    ).filter(({ row, index }) => {
      const date = getMemberReportDate(row, index, lastDayIndex);
      if ((fromDate || toDate || monthOrYearSelected) && !date) return false;
      if (fromDate && date < fromDate) return false;
      if (toDate && date > toDate) return false;
      return true;
    });

  const reasonValues = new Set();
  let hasMissingReason = false;
  dateFilteredRows.forEach(({ row }) => {
    const employeeCode = employeeCodeIndex >= 0
      ? String(row[employeeCodeIndex] ?? "").trim().toUpperCase()
      : "";
    const reason = reasonsByEmployeeCode.get(employeeCode);
    if (reason) reasonValues.add(reason);
    else hasMissingReason = true;
  });
  const previousReason = els.masterlistAttritionReason.value;
  const reasonOptions = [
    new Option("All reasons", ""),
    ...[...reasonValues]
      .sort((a, b) => a.localeCompare(b))
      .map((reason) => new Option(reason, reason)),
  ];
  if (hasMissingReason) {
    reasonOptions.push(new Option("Reason not found", "Reason not found"));
  }
  els.masterlistAttritionReason.replaceChildren(...reasonOptions);
  els.masterlistAttritionReason.value = reasonOptions.some((option) =>
      option.value === previousReason
    )
    ? previousReason
    : "";
  const selectedReason = els.masterlistAttritionReason.value;
  const filteredRows = dateFilteredRows.filter(({ row }) => {
    const employeeCode = employeeCodeIndex >= 0
      ? String(row[employeeCodeIndex] ?? "").trim().toUpperCase()
      : "";
    const reason = reasonsByEmployeeCode.get(employeeCode) || "Reason not found";
    return !selectedReason || reason === selectedReason;
  });

  const missingReasonCount = filteredRows.filter(({ row }) => {
    const employeeCode = employeeCodeIndex >= 0
      ? String(row[employeeCodeIndex] ?? "").trim().toUpperCase()
      : "";
    return !reasonsByEmployeeCode.get(employeeCode);
  }).length;
  if (missingReasonCount) {
    warnings.push(
      `${missingReasonCount} separated employee(s) have no matching REASON OF SEPARATION.`,
    );
  }

  els.masterlistAttritionTotal.textContent = String(filteredRows.length);
  renderMemberReportRows(
    els.masterlistAttritionBody,
    filteredRows.map(({ row, index }) => {
      const rawRow = state.rawRows[state.rowNumbers[index] - 1] || [];
      const employeeCode = employeeCodeIndex >= 0
        ? String(row[employeeCodeIndex] ?? "").trim()
        : "";
      const reason = reasonsByEmployeeCode.get(employeeCode.toUpperCase()) ||
        "Reason not found";
      return [
        employeeCode,
        fullNameIndex >= 0 ? row[fullNameIndex] : "",
        areaIndex >= 0 ? row[areaIndex] : "",
        positionIndex >= 0 ? row[positionIndex] : "",
        lastDayIndex >= 0
          ? formatDashboardDateLabel(row[lastDayIndex], rawRow[lastDayIndex])
          : "",
        reason,
      ];
    }),
    "No separated employees match these filters.",
  );
  els.masterlistAttritionNotice.textContent = [...new Set(warnings)].join(" ");
  els.masterlistAttritionNotice.classList.toggle("hidden", warnings.length === 0);
}

function loadMikaXlsx() {
  if (
    globalThis.XLSX && globalThis.XLSX.read && globalThis.XLSX.utils
  ) {
    return Promise.resolve(globalThis.XLSX);
  }
  if (!mikaXlsxLibraryPromise) {
    mikaXlsxLibraryPromise = new Promise((resolve, reject) => {
      const script = document.createElement("script");
      script.src = MIKA_XLSX_CDN_URL;
      script.integrity = MIKA_XLSX_INTEGRITY;
      script.crossOrigin = "anonymous";
      script.onload = () => {
        if (
          !globalThis.XLSX || !globalThis.XLSX.read ||
          !globalThis.XLSX.utils
        ) {
          script.remove();
          reject(new Error("The Excel reader did not initialize. Reload and try again."));
          return;
        }
        resolve(globalThis.XLSX);
      };
      script.onerror = () => {
        script.remove();
        reject(
          new Error("Could not load the Excel reader. Check your internet connection and try again."),
        );
      };
      document.head.append(script);
    }).catch((error) => {
      mikaXlsxLibraryPromise = null;
      throw error;
    });
  }
  return mikaXlsxLibraryPromise;
}

function openMikaUploadDialog() {
  if (!isMasterlistTemplateSheet() || !state.headers.length) return;
  state.mikaUploadReadToken += 1;
  state.readingMikaUpload = false;
  state.mikaUploadRows = null;
  els.mikaUploadForm.reset();
  els.mikaUploadFileName.textContent = "No file selected.";
  els.mikaUploadRowCount.textContent = "";
  els.mikaUploadRowCount.classList.add("hidden");
  els.mikaUploadMessage.textContent = "";
  els.mikaUploadMessage.classList.remove("error", "success");
  els.mikaUploadMessage.classList.add("hidden");
  els.submitMikaUploadButton.disabled = true;
  els.mikaUploadDialog.showModal();
}

function closeMikaUploadDialog() {
  if (state.savingMikaUpload) return;
  if (els.mikaUploadDialog.open) els.mikaUploadDialog.close();
}

function validateMikaUploadRows(rows) {
  const expectedHeaders = [
    "Employee No.",
    "Full Name",
    "Client",
    "Position",
    "Work Status",
    "Work Type",
  ];
  const expectedNormalizedHeaders = expectedHeaders.map(normalizeHeader);
  const normalizedRows = rows
    .map((row) => row.map((cell) => String(cell ?? "").trim()))
    .map((row) => {
      while (row.length && !row[row.length - 1]) row.pop();
      return row;
    })
    .filter((row) => row.some(Boolean));
  if (!normalizedRows.length) {
    throw new Error("The workbook does not contain any employee rows.");
  }

  const firstRowHeaders = normalizedRows[0].map(normalizeHeader);
  if (firstRowHeaders[0] === expectedNormalizedHeaders[0]) {
    if (
      firstRowHeaders.length !== expectedNormalizedHeaders.length ||
      firstRowHeaders.some((header, index) =>
        header !== expectedNormalizedHeaders[index]
      )
    ) {
      throw new Error(
        "The header row must be Employee No., Full Name, Client, Position, Work Status, Work Type.",
      );
    }
    normalizedRows.shift();
  }
  if (!normalizedRows.length) {
    throw new Error("The workbook does not contain any employee rows.");
  }
  if (normalizedRows.length > 5000) {
    throw new Error("Upload no more than 5,000 employee rows at a time.");
  }

  const seenEmployeeCodes = new Set();
  let totalCharacters = 0;
  return normalizedRows.map((row, index) => {
    if (row.length !== expectedHeaders.length) {
      throw new Error(`Row ${index + 1} must contain exactly six columns.`);
    }
    if (!row[0]) {
      throw new Error(`Row ${index + 1} is missing the Employee No.`);
    }
    if (!row[1]) {
      throw new Error(`Row ${index + 1} is missing the Full Name.`);
    }
    for (const cell of row) {
      if (cell.length > 1000) {
        throw new Error(
          `Row ${index + 1} contains a cell longer than 1,000 characters.`,
        );
      }
      totalCharacters += cell.length;
      if (totalCharacters > 2_000_000) {
        throw new Error("The workbook data is too large to upload.");
      }
    }
    const employeeCode = row[0].toUpperCase();
    if (seenEmployeeCodes.has(employeeCode)) {
      throw new Error(`Employee No. "${row[0]}" appears more than once.`);
    }
    seenEmployeeCodes.add(employeeCode);
    return row;
  });
}

function parseMikaUploadWorkbook(XLSX, workbook) {
  const expectedHeaders = [
    "Employee No.",
    "Full Name",
    "Client",
    "Position",
    "Work Status",
    "Work Type",
  ].map(normalizeHeader);
  const worksheets = workbook.SheetNames.map((name) => {
    const worksheet = workbook.Sheets[name];
    const rows = XLSX.utils.sheet_to_json(worksheet, {
      header: 1,
      raw: false,
      defval: "",
      blankrows: false,
    }).map((row) => row.map((cell) => String(cell ?? "").trim()));
    return {
      name,
      rows: rows.map((row) => {
        while (row.length && !row[row.length - 1]) row.pop();
        return row;
      }).filter((row) => row.some(Boolean)),
    };
  }).filter((sheet) => sheet.rows.length);
  if (!worksheets.length) {
    throw new Error("The workbook has no non-empty worksheets.");
  }

  const headerMatches = [];
  let malformedHeaderFound = false;
  for (const worksheet of worksheets) {
    worksheet.rows.forEach((row, rowIndex) => {
      const headers = row.map(normalizeHeader);
      if (headers[0] !== expectedHeaders[0]) return;
      if (
        headers.length === expectedHeaders.length &&
        headers.every((header, index) => header === expectedHeaders[index])
      ) {
        headerMatches.push({ worksheet, rowIndex });
      } else {
        malformedHeaderFound = true;
      }
    });
  }

  let rows;
  if (headerMatches.length > 1) {
    throw new Error("The workbook has more than one sheet with the MIKA headers.");
  }
  if (headerMatches.length === 1) {
    const match = headerMatches[0];
    rows = match.worksheet.rows.slice(match.rowIndex + 1);
  } else if (malformedHeaderFound) {
    throw new Error(
      "The header row must be Employee No., Full Name, Client, Position, Work Status, Work Type.",
    );
  } else if (worksheets.length === 1) {
    rows = worksheets[0].rows;
  } else {
    throw new Error(
      "Include the six column headers so the correct worksheet can be identified, or use a workbook with one non-empty sheet.",
    );
  }
  return validateMikaUploadRows(rows);
}

async function parseMikaUploadFile(file) {
  const XLSX = await loadMikaXlsx();
  const workbook = XLSX.read(await file.arrayBuffer(), {
    type: "array",
    sheetRows: 5005,
  });
  return parseMikaUploadWorkbook(XLSX, workbook);
}

function formatTardinessUploadTime(value, rawValue) {
  let text = String(value ?? "").trim();
  let match = /^(\d{1,2}):(\d{2})(?::\d{2})?\s*(AM|PM)?$/i.exec(text);
  const numericTimeText = String(rawValue ?? value ?? "").trim();
  const numericTime = typeof rawValue === "number"
    ? rawValue
    : numericTimeText
    ? Number(numericTimeText)
    : NaN;
  if (
    !match && Number.isFinite(numericTime) &&
    numericTime >= 0 && numericTime < 1
  ) {
    const totalMinutes = Math.round(numericTime * 24 * 60) % (24 * 60);
    text = `${String(Math.floor(totalMinutes / 60)).padStart(2, "0")}:${
      String(totalMinutes % 60).padStart(2, "0")
    }`;
    match = /^(\d{1,2}):(\d{2})(?::\d{2})?\s*(AM|PM)?$/i.exec(text);
  }
  if (!match) return "";
  let hours = Number(match[1]);
  const minutes = Number(match[2]);
  const meridiem = match[3]?.toUpperCase();
  if (minutes > 59 || hours > (meridiem ? 12 : 23)) return "";
  if (meridiem) {
    if (hours < 1) return "";
    hours = hours % 12 + (meridiem === "PM" ? 12 : 0);
  }
  return `${String(hours).padStart(2, "0")}:${String(minutes).padStart(2, "0")}`;
}

function parseTardinessUploadWorkbook(XLSX, workbook) {
  const aliases = {
    empcode: ["empcode", "emploc", "employee code", "emp code"],
    fullname: ["name", "full name", "fullname", "employee name"],
    week: ["week"],
    date: ["date"],
    timein: ["time in", "timein"],
    lateperminute: ["late (per minute)", "late per minute", "lateperminute"],
    label: ["label"],
    laterange: ["late range", "laterange"],
  };
  const requiredFields = [
    "empcode",
    "fullname",
    "week",
    "date",
    "timein",
    "lateperminute",
    "label",
  ];
  const normalizedAliases = Object.fromEntries(
    Object.entries(aliases).map(([field, names]) => [
      field,
      new Set(names.map(normalizeHeader)),
    ]),
  );
  const sheets = workbook.SheetNames.map((name) => {
    const worksheet = workbook.Sheets[name];
    const options = { header: 1, defval: "", blankrows: true };
    const formattedRows = XLSX.utils.sheet_to_json(worksheet, {
      ...options,
      raw: false,
    });
    const rawRows = XLSX.utils.sheet_to_json(worksheet, {
      ...options,
      raw: true,
    });
    return { name, formattedRows, rawRows };
  }).filter((sheet) => sheet.formattedRows.some((row) =>
    row.some((cell) => String(cell ?? "").trim())
  ));
  if (!sheets.length) {
    throw new Error("The workbook has no non-empty worksheets.");
  }

  const matches = [];
  let malformedHeaderFound = false;
  for (const sheet of sheets) {
    for (let rowIndex = 0; rowIndex < Math.min(sheet.formattedRows.length, 50); rowIndex += 1) {
      const row = sheet.formattedRows[rowIndex] || [];
      const columnIndexes = {};
      for (const [field, fieldAliases] of Object.entries(normalizedAliases)) {
        const found = row.flatMap((cell, index) =>
          fieldAliases.has(normalizeHeader(cell)) ? [index] : []
        );
        if (found.length === 1) columnIndexes[field] = found[0];
        else if (found.length > 1) columnIndexes[field] = -1;
      }
      if (columnIndexes.empcode === undefined) continue;
      if (
        requiredFields.every((field) =>
          Number.isInteger(columnIndexes[field]) && columnIndexes[field] >= 0
        ) &&
        (columnIndexes.laterange === undefined || columnIndexes.laterange >= 0)
      ) {
        matches.push({ sheet, headerRowIndex: rowIndex, columnIndexes });
      } else {
        malformedHeaderFound = true;
      }
    }
  }
  if (matches.length > 1) {
    throw new Error("The workbook has more than one worksheet with tardiness headers.");
  }
  if (!matches.length) {
    if (malformedHeaderFound) {
      throw new Error(
        "The header row needs unique EMPCODE/EMPLOC, NAME, WEEK, DATE, TIME IN, LATE (PER MINUTE), and LABEL columns.",
      );
    }
    throw new Error(
      "Could not find the tardiness headers. Include EMPCODE or EMPLOC, NAME, WEEK, DATE, TIME IN, LATE (PER MINUTE), and LABEL.",
    );
  }

  const { sheet, headerRowIndex, columnIndexes } = matches[0];
  const rows = [];
  const errors = [];
  for (
    let rowIndex = headerRowIndex + 1;
    rowIndex < sheet.formattedRows.length;
    rowIndex += 1
  ) {
    const row = sheet.formattedRows[rowIndex] || [];
    if (!row.some((cell) => String(cell ?? "").trim())) continue;
    const rawRow = sheet.rawRows[rowIndex] || [];
    const excelRowNumber = rowIndex + 1;
    const value = (field) => String(row[columnIndexes[field]] ?? "").trim();
    const empcode = value("empcode").toUpperCase();
    const fullname = value("fullname");
    const week = value("week");
    const dateValue = String(row[columnIndexes.date] ?? "").trim().replace(
      /^(?:Mon(?:day)?|Tue(?:sday)?|Wed(?:nesday)?|Thu(?:rsday)?|Fri(?:day)?|Sat(?:urday)?|Sun(?:day)?)\s*,\s*/i,
      "",
    );
    const date = parseDashboardDate(
      dateValue,
      rawRow[columnIndexes.date],
    );
    const timein = formatTardinessUploadTime(
      row[columnIndexes.timein],
      rawRow[columnIndexes.timein],
    );
    const lateperminute = value("lateperminute");
    const label = value("label").toUpperCase();
    const expectedLateRange = getTardinessLateRange(label);
    const excelLateRange = columnIndexes.laterange === undefined
      ? ""
      : value("laterange");
    const issues = [];
    if (!empcode) issues.push("missing employee code");
    if (!fullname) issues.push("missing name");
    if (!week) issues.push("missing WEEK");
    if (!date) issues.push("invalid date");
    if (!timein) issues.push("invalid time in");
    if (!lateperminute) issues.push("missing late minutes");
    if (!label) issues.push("missing label");
    else if (!expectedLateRange) issues.push("label does not map to a late range");
    if (
      excelLateRange &&
      normalizeHeader(excelLateRange) !== normalizeHeader(expectedLateRange)
    ) {
      issues.push(`late range "${excelLateRange}" does not match LABEL (${expectedLateRange || "no range"})`);
    }
    if (issues.length) {
      errors.push(`Excel row ${excelRowNumber}: ${issues.join(", ")}.`);
      continue;
    }
    const dateIso = date.toISOString().slice(0, 10);
    rows.push({
      excelRowNumber,
      empcode,
      excelName: fullname,
      date: dateIso,
      week,
      timein: formatTardinessTime(timein),
      lateperminute,
      label,
    });
  }
  if (errors.length) {
    throw new Error(errors.slice(0, 10).join(" ") +
      (errors.length > 10 ? ` ${errors.length - 10} more row errors.` : ""));
  }
  if (!rows.length) {
    throw new Error("The worksheet contains no tardiness rows below its header.");
  }
  if (rows.length > MAX_TARDINESS_UPLOAD_ROWS) {
    throw new Error(
      `Upload no more than ${MAX_TARDINESS_UPLOAD_ROWS} tardiness rows at a time.`,
    );
  }
  return rows;
}

function parseAbsentUploadWorkbook(XLSX, workbook) {
  const aliases = {
    empcode: ["empcode", "emploc", "employee code", "emp code"],
    fullname: ["name", "full name", "fullname", "employee name"],
    week: ["week"],
    date: ["date"],
    relievers: ["relievers"],
    specificreasonofabsent: ["specific reason of absent"],
    typeofleave: ["type of leave"],
    withinformtocoordinator: ["with inform to coor", "with inform to coordinator"],
    withleaveform: ["with leave form", "with leave form yes or no"],
    remarks: ["remarks"],
    transfertoidr: ["transfer to idr", "transfer to idr yes or no"],
  };
  const requiredFields = [
    "empcode",
    "fullname",
    "week",
    "date",
    "typeofleave",
    "withinformtocoordinator",
    "withleaveform",
    "transfertoidr",
  ];
  const normalizedAliases = Object.fromEntries(
    Object.entries(aliases).map(([field, names]) => [
      field,
      new Set(names.map(normalizeHeader)),
    ]),
  );
  const sheets = workbook.SheetNames.map((name) => {
    const worksheet = workbook.Sheets[name];
    const options = { header: 1, defval: "", blankrows: true };
    return {
      name,
      formattedRows: XLSX.utils.sheet_to_json(worksheet, {
        ...options,
        raw: false,
      }),
      rawRows: XLSX.utils.sheet_to_json(worksheet, {
        ...options,
        raw: true,
      }),
    };
  }).filter((sheet) => sheet.formattedRows.some((row) =>
    row.some((cell) => String(cell ?? "").trim())
  ));
  if (!sheets.length) {
    throw new Error("The workbook has no non-empty worksheets.");
  }

  const matches = [];
  let malformedHeaderFound = false;
  for (const sheet of sheets) {
    for (let rowIndex = 0; rowIndex < Math.min(sheet.formattedRows.length, 50); rowIndex += 1) {
      const row = sheet.formattedRows[rowIndex] || [];
      const columnIndexes = {};
      for (const [field, fieldAliases] of Object.entries(normalizedAliases)) {
        const found = row.flatMap((cell, index) =>
          fieldAliases.has(normalizeHeader(cell)) ? [index] : []
        );
        if (found.length === 1) columnIndexes[field] = found[0];
        else if (found.length > 1) columnIndexes[field] = -1;
      }
      if (columnIndexes.empcode === undefined) continue;
      if (
        !Object.values(columnIndexes).some((index) => index === -1) &&
        requiredFields.every((field) =>
          Number.isInteger(columnIndexes[field]) && columnIndexes[field] >= 0
        )
      ) {
        matches.push({ sheet, headerRowIndex: rowIndex, columnIndexes });
      } else {
        malformedHeaderFound = true;
      }
    }
  }
  if (matches.length > 1) {
    throw new Error("The workbook has more than one worksheet with absent headers.");
  }
  if (!matches.length) {
    const requiredHeaders =
      "EMPCODE, FULL NAME, WEEK, DATE, TYPE OF LEAVE, WITH INFORM TO COOR, WITH LEAVE FORM, and TRANSFER TO IDR";
    throw new Error(malformedHeaderFound
      ? `The header row needs unique ${requiredHeaders} columns.`
      : `Could not find the absent headers. Include ${requiredHeaders}.`);
  }

  const { sheet, headerRowIndex, columnIndexes } = matches[0];
  const rows = [];
  const errors = [];
  for (
    let rowIndex = headerRowIndex + 1;
    rowIndex < sheet.formattedRows.length;
    rowIndex += 1
  ) {
    const row = sheet.formattedRows[rowIndex] || [];
    if (!row.some((cell) => String(cell ?? "").trim())) continue;
    const rawRow = sheet.rawRows[rowIndex] || [];
    const excelRowNumber = rowIndex + 1;
    const value = (field) =>
      Number.isInteger(columnIndexes[field]) && columnIndexes[field] >= 0
        ? String(row[columnIndexes[field]] ?? "").trim()
        : "";
    const empcode = value("empcode").toUpperCase();
    const fullname = value("fullname");
    const week = value("week");
    const dateValue = String(row[columnIndexes.date] ?? "").trim().replace(
      /^(?:Mon(?:day)?|Tue(?:sday)?|Wed(?:nesday)?|Thu(?:rsday)?|Fri(?:day)?|Sat(?:urday)?|Sun(?:day)?)\s*,\s*/i,
      "",
    );
    const date = parseDashboardDate(dateValue, rawRow[columnIndexes.date]);
    const typeofleave = value("typeofleave").toUpperCase();
    const withinformtocoordinator = value("withinformtocoordinator").toUpperCase();
    const withleaveform = value("withleaveform").toUpperCase();
    const transfertoidr = value("transfertoidr").toUpperCase();
    const issues = [];
    if (!empcode) issues.push("missing employee code");
    if (!fullname) issues.push("missing name");
    if (!week) issues.push("missing WEEK");
    if (!date) issues.push("invalid date");
    if (!typeofleave) issues.push("missing TYPE OF LEAVE");
    if (!withinformtocoordinator) issues.push("missing WITH INFORM TO COOR");
    if (!withleaveform) issues.push("missing WITH LEAVE FORM");
    if (!transfertoidr) issues.push("missing TRANSFER TO IDR");
    if (issues.length) {
      errors.push(`Excel row ${excelRowNumber}: ${issues.join(", ")}.`);
      continue;
    }
    rows.push({
      excelRowNumber,
      empcode,
      excelName: fullname,
      fullname,
      date: date.toISOString().slice(0, 10),
      week,
      relievers: value("relievers"),
      specificreasonofabsent: value("specificreasonofabsent"),
      typeofleave,
      withinformtocoordinator,
      withleaveform,
      transfertoidr,
      remarks: value("remarks"),
    });
  }
  if (errors.length) {
    throw new Error(errors.slice(0, 10).join(" ") +
      (errors.length > 10 ? ` ${errors.length - 10} more row errors.` : ""));
  }
  if (!rows.length) {
    throw new Error("The worksheet contains no absent entries below its header.");
  }
  if (rows.length > MAX_TARDINESS_UPLOAD_ROWS) {
    throw new Error(
      `Upload no more than ${MAX_TARDINESS_UPLOAD_ROWS} absent entries at a time.`,
    );
  }
  return rows;
}

async function parseTardinessUploadFile(file) {
  const XLSX = await loadMikaXlsx();
  const workbook = XLSX.read(await file.arrayBuffer(), {
    type: "array",
    sheetRows: 10000,
  });
  return isAbsentMonitoringDashboard()
    ? parseAbsentUploadWorkbook(XLSX, workbook)
    : parseTardinessUploadWorkbook(XLSX, workbook);
}

function tardinessUploadDuplicateKey(empCode, fullname, timeIn, rawTimeIn) {
  const normalizedCode = String(empCode ?? "").trim().toUpperCase();
  const normalizedName = String(fullname ?? "")
    .trim()
    .replace(/\s+/g, " ")
    .toUpperCase();
  const normalizedTime = formatTardinessUploadTime(timeIn, rawTimeIn);
  if (!normalizedCode || !normalizedName || !normalizedTime) return "";
  return JSON.stringify([normalizedCode, normalizedName, normalizedTime]);
}

function findTardinessUploadDuplicates(uploadRows, values, rawValues) {
  if (!Array.isArray(values)) {
    throw new Error("The system sheet returned invalid data for duplicate validation.");
  }
  const systemRawValues = Array.isArray(rawValues) ? rawValues : [];
  const headerRowNumber = detectHeaderRow(values);
  if (!headerRowNumber) {
    throw new Error("Could not find the header row in the current Tardiness sheet.");
  }
  const headers = values[headerRowNumber - 1] || [];
  const findColumn = (aliases) => {
    const aliasKeys = new Set(aliases.map(normalizeHeader));
    const indexes = headers.flatMap((header, index) =>
      aliasKeys.has(normalizeHeader(header)) ? [index] : []
    );
    return indexes.length === 1 ? indexes[0] : -1;
  };
  const columns = {
    empcode: findColumn(["EMPLOC", "EMPCODE", "EMPLOYEE CODE", "EMP CODE"]),
    fullname: findColumn(["FULLNAME", "FULL NAME", "EMPLOYEE NAME", "NAME"]),
    timein: findColumn(["TIME IN", "TIMEIN"]),
  };
  const missingColumns = Object.entries(columns)
    .filter(([, index]) => index < 0)
    .map(([field]) =>
      field === "empcode" ? "EMPLOC/EMPCODE" :
      field === "fullname" ? "FULL NAME" : "TIME IN"
    );
  if (missingColumns.length) {
    throw new Error(
      `Duplicate validation needs unique ${missingColumns.join(", ")} columns in the system sheet.`,
    );
  }

  const systemRowsByKey = new Map();
  for (let rowIndex = headerRowNumber; rowIndex < values.length; rowIndex += 1) {
    const row = values[rowIndex] || [];
    const rawRow = systemRawValues[rowIndex] || [];
    const key = tardinessUploadDuplicateKey(
      row[columns.empcode],
      row[columns.fullname],
      row[columns.timein],
      rawRow[columns.timein],
    );
    if (!key) continue;
    const existing = systemRowsByKey.get(key) || [];
    const timeIn = formatTardinessUploadTime(
      row[columns.timein],
      rawRow[columns.timein],
    );
    existing.push({
      rowNumber: rowIndex + 1,
      empcode: String(row[columns.empcode] ?? "").trim(),
      fullname: String(row[columns.fullname] ?? "").trim(),
      timein: formatTardinessTime(timeIn),
    });
    systemRowsByKey.set(key, existing);
  }

  return uploadRows.flatMap((fileRow, uploadIndex) => {
    const key = tardinessUploadDuplicateKey(
      fileRow.empcode,
      fileRow.fullname,
      fileRow.timein,
    );
    const matches = key ? systemRowsByKey.get(key) || [] : [];
    return matches.length
      ? [{ uploadIndex, fileRow, systemRows: matches, selected: false }]
      : [];
  });
}

function absentUploadDuplicateKey(row) {
  const empCode = String(row.empcode ?? "").trim().toUpperCase();
  const date = String(row.date ?? "").trim();
  const leaveType = normalizeHeader(row.typeofleave);
  const reason = normalizeHeader(row.specificreasonofabsent);
  return empCode && date ? JSON.stringify([empCode, date, leaveType, reason]) : "";
}

function findAbsentUploadDuplicates(uploadRows, values, rawValues) {
  if (!Array.isArray(values)) {
    throw new Error("The system sheet returned invalid data for duplicate validation.");
  }
  const systemRawValues = Array.isArray(rawValues) ? rawValues : [];
  let headerRowIndex = -1;
  let columns = null;
  for (let rowIndex = 0; rowIndex < Math.min(values.length, 50); rowIndex += 1) {
    const headers = values[rowIndex] || [];
    const findColumn = (aliases) => {
      const aliasKeys = new Set(aliases.map(normalizeHeader));
      const indexes = headers.flatMap((header, index) =>
        aliasKeys.has(normalizeHeader(header)) ? [index] : []
      );
      return indexes.length === 1 ? indexes[0] : -1;
    };
    const candidate = {
      empcode: findColumn(["EMPCODE", "EMPLOYEE CODE", "EMP CODE"]),
      date: findColumn(["DATE"]),
      typeofleave: findColumn(["TYPE OF LEAVE"]),
      specificreasonofabsent: findColumn(["SPECIFIC REASON OF ABSENT"]),
      fullname: findColumn(["FULLNAME", "FULL NAME", "EMPLOYEE NAME", "NAME"]),
    };
    if (
      candidate.empcode >= 0 && candidate.date >= 0 &&
      candidate.typeofleave >= 0 && candidate.specificreasonofabsent >= 0 &&
      candidate.fullname >= 0
    ) {
      headerRowIndex = rowIndex;
      columns = candidate;
      break;
    }
  }
  if (!columns) {
    throw new Error(
      "Duplicate validation needs unique EMPCODE, FULL NAME, DATE, TYPE OF LEAVE, and SPECIFIC REASON OF ABSENT columns in the system sheet.",
    );
  }

  const systemRowsByKey = new Map();
  for (let rowIndex = headerRowIndex + 1; rowIndex < values.length; rowIndex += 1) {
    const row = values[rowIndex] || [];
    const rawRow = systemRawValues[rowIndex] || [];
    const date = parseDashboardDate(row[columns.date], rawRow[columns.date]);
    if (!date) continue;
    const systemRow = {
      empcode: String(row[columns.empcode] ?? "").trim(),
      fullname: String(row[columns.fullname] ?? "").trim(),
      date: date.toISOString().slice(0, 10),
      typeofleave: String(row[columns.typeofleave] ?? "").trim(),
      specificreasonofabsent: String(
        row[columns.specificreasonofabsent] ?? "",
      ).trim(),
    };
    const key = absentUploadDuplicateKey(systemRow);
    if (!key) continue;
    const existing = systemRowsByKey.get(key) || [];
    existing.push({ rowNumber: rowIndex + 1, ...systemRow });
    systemRowsByKey.set(key, existing);
  }

  return uploadRows.flatMap((fileRow, uploadIndex) => {
    const key = absentUploadDuplicateKey(fileRow);
    const matches = key ? systemRowsByKey.get(key) || [] : [];
    return matches.length
      ? [{ uploadIndex, fileRow, systemRows: matches, selected: false }]
      : [];
  });
}

function getTardinessUploadRowsToImport(uploadRows, duplicates) {
  const duplicateIndexes = new Set(
    duplicates.map((duplicate) => duplicate.uploadIndex),
  );
  return uploadRows.filter((row, index) => !duplicateIndexes.has(index));
}

function createTardinessDuplicateCell(value) {
  const cell = document.createElement("td");
  cell.textContent = value || "—";
  return cell;
}

function showTardinessUploadSuccess(rows, addedCount, refreshed) {
  const label = getMonitoringLabel().toLowerCase();
  const isAbsentEntry = isAbsentMonitoringDashboard();
  els.tardinessUploadSuccessStatus.textContent = refreshed
    ? `${addedCount} ${label} ${
      addedCount === 1 ? "entry was" : "entries were"
    } successfully uploaded.`
    : `${addedCount} ${label} ${
      addedCount === 1 ? "entry was" : "entries were"
    } uploaded, but the table could not refresh. Use Refresh to verify the current table.`;
  setMonitoringUploadTableHeaders(
    ".tardiness-upload-success-dialog thead tr",
    isAbsentEntry
      ? [
        "EMPLOYEE CODE",
        "FULL NAME",
        "DATE",
        "WEEK",
        "SECTION / BUILDING",
        "POSITION",
        "RELIEVERS",
        "SPECIFIC REASON OF ABSENT",
        "TYPE OF LEAVE",
        "WITH INFORM TO COOR",
        "WITH LEAVE FORM",
        "TRANSFER TO IDR",
        "REMARKS",
      ]
      : [
        "EMPLOC / EMPCODE",
        "FULL NAME",
        "DATE",
        "WEEK",
        "SECTION / BUILDING",
        "POSITION",
        "TIME IN",
        "LATE MINUTES",
        "LABEL",
      ],
  );
  els.tardinessUploadSuccessList.replaceChildren();
  rows.forEach((row) => {
    const tableRow = document.createElement("tr");
    const values = isAbsentEntry
      ? [
        row.empcode,
        row.fullname,
        row.date,
        row.week,
        row.sectionbldg,
        row.position,
        row.relievers,
        row.specificreasonofabsent,
        row.typeofleave,
        row.withinformtocoordinator,
        row.withleaveform,
        row.transfertoidr,
        row.remarks,
      ]
      : [
        row.empcode,
        row.fullname,
        row.date,
        row.week,
        row.sectionbldg,
        row.position,
        row.timein,
        row.lateperminute,
        row.label,
      ];
    values.forEach((value) => {
      tableRow.appendChild(createTardinessDuplicateCell(value));
    });
    els.tardinessUploadSuccessList.appendChild(tableRow);
  });
  els.tardinessUploadSuccessDialog.showModal();
}

function setAttendanceArchiveDateRange(values, subheaderRowNumber) {
  const dateGroups = isAttendanceGroupedDateSheet()
    ? getAttendanceDateGroups()
    : getAttendanceDateColumns().map((column) => ({
      ...column,
      columns: [{ index: column.index }],
    }));
  const groupsWithValues = dateGroups.filter((group) => {
    for (
      let rowIndex = state.headerRowNumber;
      rowIndex < values.length;
      rowIndex += 1
    ) {
      if (rowIndex + 1 === subheaderRowNumber) continue;
      if (
        group.columns.some((column) =>
          String(values[rowIndex]?.[column.index] ?? "").trim()
        )
      ) return true;
    }
    return false;
  });
  const groupsToShow = groupsWithValues.length ? groupsWithValues : dateGroups;
  if (!groupsToShow.length) {
    updateAttendanceDateDefaults();
    return;
  }
  const dates = groupsToShow.map((group) => group.date).sort(
    (first, second) => first - second,
  );
  const formatInputDate = (date) => date.toISOString().slice(0, 10);
  els.attendanceFromDate.value = formatInputDate(dates[0]);
  els.attendanceToDate.value = formatInputDate(dates[dates.length - 1]);
  syncFormattedDatePicker(els.attendanceFromDate);
  syncFormattedDatePicker(els.attendanceToDate);
}

function loadTardinessArchiveIntoDashboard(values, archive, rawValues = values) {
  const headerRowNumber = detectHeaderRow(values);
  if (!headerRowNumber) {
    throw new Error("The selected archive does not contain a recognizable header row.");
  }
  const headers = [...(values[headerRowNumber - 1] || [])].map((value) =>
    String(value ?? "").trim()
  );
  while (headers.length && !headers[headers.length - 1]) headers.pop();
  if (!headers.length) {
    throw new Error("The selected archive does not contain table columns.");
  }
  state.displayRows = values;
  state.rawRows = rawValues;
  state.headerRowNumber = headerRowNumber;
  state.headers = headers;
  state.rows = [];
  state.rowNumbers = [];
  if (isAttendanceDashboard()) {
    els.attendanceFromDate.value = "";
    els.attendanceToDate.value = "";
    const subheaderRowNumber = isAttendanceGroupedDateSheet()
      ? getAttendanceDateSubheaderRowNumber()
      : -1;
    setAttendanceArchiveDateRange(values, subheaderRowNumber);
  }
  const attendanceSubheaderRowNumber =
    isAttendanceDashboard() && isAttendanceGroupedDateSheet()
      ? getAttendanceDateSubheaderRowNumber()
      : -1;
  const displayedColumnIndexes = isAttendanceDashboard()
    ? getVisibleColumns().map((column) => column.index)
    : [];
  values.slice(headerRowNumber).forEach((row, index) => {
    const rowNumber = headerRowNumber + index + 1;
    if (rowNumber === attendanceSubheaderRowNumber) return;
    const rowHasData = isAttendanceDashboard() && displayedColumnIndexes.length
      ? displayedColumnIndexes.some((columnIndex) =>
        String(row[columnIndex] ?? "").trim()
      )
      : row?.some((value) => String(value ?? "").trim());
    if (!rowHasData) return;
    state.rows.push(row);
    state.rowNumbers.push(rowNumber);
  });
  state.rowIndexByReference = new Map(
    state.rows.map((row, index) => [row, index]),
  );
  state.masterlistStatusCounts = null;
  state.tardinessArchiveMode = true;
  state.tardinessArchiveName = archive.archive_name.startsWith("# ")
    ? archive.archive_name
    : `# ${archive.archive_name}`;
  els.dashboardTitle.textContent = state.tardinessArchiveName;
  els.searchInput.value = "";
  resetMonitoringDateFilters();
  updateMonitoringWeekOptions();
  updateSectionFilterOptions();
  renderTable();
}

async function loadTardinessArchiveValues() {
  const archiveId = els.tardinessArchiveSelect.value;
  if (!archiveId) return;
  const readToken = ++state.tardinessArchiveReadToken;
  state.loadingTardinessArchives = true;
  els.tardinessArchiveStatus.classList.remove("error");
  els.tardinessArchiveStatus.textContent = "Loading archived data...";
  updateCrudControls();
  updateRefreshButton();
  try {
    const result = await api(
      isAttendanceDashboard()
        ? "attendanceArchiveValues"
        : "tardinessArchiveValues",
      {
        sheetName: state.sheetName,
        archiveId,
      },
    );
    if (
      readToken !== state.tardinessArchiveReadToken ||
      !els.tardinessArchiveDialog.open ||
      archiveId !== els.tardinessArchiveSelect.value
    ) return;
    const archive = state.tardinessArchives.find((item) => item.id === archiveId);
    if (!archive) {
      throw new Error("The selected archived backup is no longer available.");
    }
    loadTardinessArchiveIntoDashboard(
      result.values || [],
      archive,
      result.rawValues || result.values || [],
    );
    els.tardinessArchiveDialog.close();
  } catch (error) {
    if (readToken !== state.tardinessArchiveReadToken) return;
    els.tardinessArchiveStatus.classList.add("error");
    els.tardinessArchiveStatus.textContent =
      error.message || "Could not load the selected archive.";
  } finally {
    if (readToken === state.tardinessArchiveReadToken) {
      state.loadingTardinessArchives = false;
      updateCrudControls();
      updateRefreshButton();
      applyPendingAppUpdate();
    }
  }
}

async function openTardinessArchives() {
  if (
    (!isTardinessSummaryDashboard() && !isAttendanceDashboard()) ||
    state.profile?.role !== "master_admin" ||
    state.loadingTardinessArchives ||
    state.savingTardinessBackup ||
    state.tardinessArchiveMode
  ) return;
  const monitoringTitle = isAttendanceDashboard()
    ? "Attendance"
    : getMonitoringLabel();
  const monitoringLabel = monitoringTitle.toLowerCase();
  const readToken = ++state.tardinessArchiveReadToken;
  state.loadingTardinessArchives = true;
  state.tardinessArchives = [];
  els.tardinessArchiveSelect.replaceChildren();
  els.tardinessArchiveSelect.disabled = true;
  els.tardinessArchiveStatus.classList.remove("error");
  els.tardinessArchiveStatus.textContent = "Loading available backups...";
  els.tardinessArchiveDialog.querySelector(".eyebrow").textContent =
    `${monitoringTitle} monitoring`;
  els.tardinessArchiveTitle.textContent = `Choose an archived ${monitoringLabel} backup`;
  els.tardinessArchiveDialog.showModal();
  updateCrudControls();
  updateRefreshButton();
  try {
    const result = await api(
      isAttendanceDashboard()
        ? "attendanceArchiveList"
        : "tardinessArchiveList",
      { sheetName: state.sheetName },
    );
    if (
      readToken !== state.tardinessArchiveReadToken ||
      !els.tardinessArchiveDialog.open
    ) return;
    state.tardinessArchives = Array.isArray(result.archives)
      ? result.archives
      : [];
    if (!state.tardinessArchives.length) {
      const option = document.createElement("option");
      option.value = "";
      option.textContent = "No backups yet";
      els.tardinessArchiveSelect.appendChild(option);
      els.tardinessArchiveStatus.textContent =
        isAttendanceDashboard()
          ? "No Attendance backups have been saved in the archive folder."
          : `No ${monitoringLabel} backups have been created for this sheet.`;
      return;
    }
    state.tardinessArchives.forEach((archive) => {
      const option = document.createElement("option");
      option.value = archive.id;
      option.textContent = isAttendanceDashboard()
        ? archive.archive_name
        : `${archive.archive_name} (${archive.record_count} ${
          archive.record_count === 1 ? "entry" : "entries"
        })`;
      els.tardinessArchiveSelect.appendChild(option);
    });
    els.tardinessArchiveSelect.disabled = false;
    await loadTardinessArchiveValues();
  } catch (error) {
    if (readToken !== state.tardinessArchiveReadToken) return;
    els.tardinessArchiveStatus.classList.add("error");
    els.tardinessArchiveStatus.textContent =
      error.message || `Could not load ${monitoringLabel} backups.`;
  } finally {
    if (readToken === state.tardinessArchiveReadToken) {
      state.loadingTardinessArchives = false;
      updateCrudControls();
      updateRefreshButton();
      applyPendingAppUpdate();
    }
  }
}

function updateTardinessDuplicateUploadButton() {
  const duplicates = state.tardinessUploadDuplicates;
  const uploadRows = state.tardinessUploadRows || [];
  const isAbsentEntry = isAbsentMonitoringDashboard();
  const label = getMonitoringLabel().toLowerCase();
  const totalRows = uploadRows.length;
  const importableCount = getTardinessUploadRowsToImport(
    uploadRows,
    duplicates,
  ).length;
  const nonDuplicateLabel = isAbsentEntry ? "non-matching" : "non-duplicate";
  els.uploadSelectedTardinessRowsButton.disabled =
    importableCount === 0 || state.savingTardinessUpload;
  els.uploadSelectedTardinessRowsButton.textContent = importableCount
    ? `Upload ${importableCount} ${nonDuplicateLabel} ${
      importableCount === 1 ? "entry" : "entries"
    }`
    : `No ${nonDuplicateLabel} entries`;
  const nonDuplicateCount = totalRows - duplicates.length;
  els.tardinessUploadDuplicateSummary.textContent = duplicates.length
    ? `${duplicates.length} uploaded ${
      duplicates.length === 1 ? "row matches" : "rows match"
    } system data on ${
      isAbsentEntry
        ? "EMPCODE, DATE, TYPE OF LEAVE, and SPECIFIC REASON OF ABSENT"
        : "EMPLOC/EMPCODE, FULL NAME, and TIME IN"
    }. The ${nonDuplicateCount} ${nonDuplicateLabel} ${
      nonDuplicateCount === 1 ? "entry is" : "entries are"
    } included automatically. Matching rows are never uploaded. If any are checked, you will be asked to confirm uploading only the non-matching entries.`
    : `No matching entries found. All ${totalRows} uploaded ${
      totalRows === 1 ? "entry is" : "entries are"
    } ready to upload to ${label} monitoring.`;
}

function renderTardinessUploadDuplicateReview() {
  const duplicates = state.tardinessUploadDuplicates;
  els.tardinessUploadDuplicateList.replaceChildren();
  const isAbsentEntry = isAbsentMonitoringDashboard();
  setMonitoringUploadTableHeaders(
    ".tardiness-upload-duplicate-dialog thead tr",
    isAbsentEntry
      ? ["SOURCE", "EMPLOYEE CODE", "FULL NAME", "DATE", "SPECIFIC REASON"]
      : ["SOURCE", "EMPLOC / EMPCODE", "FULL NAME", "TIME IN"],
  );
  const duplicateGroups = new Map();
  duplicates.forEach((duplicate) => {
    const key = isAbsentEntry
      ? absentUploadDuplicateKey(duplicate.fileRow)
      : tardinessUploadDuplicateKey(
        duplicate.fileRow.empcode,
        duplicate.fileRow.fullname,
        duplicate.fileRow.timein,
      );
    const group = duplicateGroups.get(key) || {
      fileDuplicates: [],
      systemRows: duplicate.systemRows,
    };
    group.fileDuplicates.push(duplicate);
    duplicateGroups.set(key, group);
  });

  duplicateGroups.forEach((group) => {
    group.fileDuplicates.forEach((duplicate, index) => {
      const fileRow = document.createElement("tr");
      fileRow.className = "tardiness-upload-duplicate-file-row";
      if (index === 0) {
        fileRow.classList.add("tardiness-upload-duplicate-group-start");
      }
      const fileLabel = document.createElement("label");
      fileLabel.className = "tardiness-upload-duplicate-source-label";
      const checkbox = document.createElement("input");
      checkbox.type = "checkbox";
      checkbox.checked = duplicate.selected;
      checkbox.setAttribute(
        "aria-label",
        `Select duplicate Excel row ${duplicate.fileRow.excelRowNumber}; it will not be uploaded`,
      );
      checkbox.addEventListener("change", () => {
        duplicate.selected = checkbox.checked;
        updateTardinessDuplicateUploadButton();
      });
      const fileSource = document.createElement("span");
      fileSource.textContent = "FROM EXCEL";
      fileLabel.append(checkbox, fileSource);
      const fileSourceCell = document.createElement("td");
      fileSourceCell.appendChild(fileLabel);
      fileRow.append(
        fileSourceCell,
        createTardinessDuplicateCell(duplicate.fileRow.empcode),
        createTardinessDuplicateCell(duplicate.fileRow.fullname),
        createTardinessDuplicateCell(
          isAbsentEntry ? duplicate.fileRow.date : duplicate.fileRow.timein,
        ),
      );
      if (isAbsentEntry) {
        fileRow.appendChild(
          createTardinessDuplicateCell(duplicate.fileRow.specificreasonofabsent),
        );
      }
      els.tardinessUploadDuplicateList.appendChild(fileRow);
    });

    group.systemRows.forEach((systemRow) => {
      const systemRowElement = document.createElement("tr");
      systemRowElement.className = "tardiness-upload-duplicate-system-row";
      const systemLabel = document.createElement("div");
      systemLabel.className = "tardiness-upload-duplicate-source-system";
      systemLabel.textContent = "FROM SYSTEM";
      const systemSourceCell = document.createElement("td");
      systemSourceCell.appendChild(systemLabel);
      systemRowElement.append(
        systemSourceCell,
        createTardinessDuplicateCell(systemRow.empcode),
        createTardinessDuplicateCell(systemRow.fullname),
        createTardinessDuplicateCell(
          isAbsentEntry ? systemRow.date : systemRow.timein,
        ),
      );
      if (isAbsentEntry) {
        systemRowElement.appendChild(
          createTardinessDuplicateCell(systemRow.specificreasonofabsent),
        );
      }
      els.tardinessUploadDuplicateList.appendChild(systemRowElement);
    });
  });
  updateTardinessDuplicateUploadButton();
}

function setMonitoringUploadTableHeaders(selector, labels) {
  const headerRow = document.querySelector(selector);
  if (!headerRow) return;
  headerRow.replaceChildren(...labels.map((label) => {
    const header = document.createElement("th");
    header.scope = "col";
    header.textContent = label;
    return header;
  }));
}

function openTardinessUploadDialog() {
  if (
    !isTardinessSummaryDashboard() || isAbsentMonitoringDashboard() ||
    !state.headers.length ||
    state.tardinessArchiveMode
  ) return;
  const monitoringLabel = getMonitoringLabel();
  const isAbsentEntry = isAbsentMonitoringDashboard();
  state.tardinessUploadReadToken += 1;
  state.readingTardinessUpload = false;
  state.validatingTardinessUpload = false;
  state.tardinessUploadRows = null;
  state.tardinessUploadDuplicates = [];
  els.tardinessUploadForm.reset();
  els.tardinessUploadDialog.querySelector(".eyebrow").textContent =
    `${monitoringLabel} monitoring`;
  els.tardinessUploadDialog.querySelector("h2").textContent =
    `Upload ${monitoringLabel} Excel entries`;
  els.tardinessUploadDuplicateDialog.querySelector(".eyebrow").textContent =
    `${monitoringLabel} monitoring`;
  els.tardinessUploadDuplicateDialog.querySelector("h2").textContent = isAbsentEntry
    ? "Review matching entries"
    : "Review duplicate entries";
  els.tardinessUploadSuccessDialog.querySelector(".eyebrow").textContent =
    `${monitoringLabel} monitoring`;
  els.tardinessUploadSuccessDialog.querySelector("h2").textContent =
    `${monitoringLabel} upload complete`;
  els.submitTardinessUploadButton.textContent = "Validate";
  els.tardinessUploadFileName.textContent = "No file selected.";
  els.tardinessUploadRowCount.textContent = "";
  els.tardinessUploadRowCount.classList.add("hidden");
  els.tardinessUploadMessage.textContent = "";
  els.tardinessUploadMessage.classList.remove("error", "success");
  els.tardinessUploadMessage.classList.add("hidden");
  els.submitTardinessUploadButton.disabled = true;
  els.tardinessUploadDialog.showModal();
}

async function updateTardinessUploadPreview() {
  const readToken = ++state.tardinessUploadReadToken;
  const file = els.tardinessUploadFile.files[0];
  state.tardinessUploadRows = null;
  state.tardinessUploadDuplicates = [];
  els.tardinessUploadFileName.textContent = file
    ? file.name
    : "No file selected.";
  els.tardinessUploadRowCount.textContent = "";
  els.tardinessUploadRowCount.classList.add("hidden");
  els.tardinessUploadMessage.textContent = "";
  els.tardinessUploadMessage.classList.remove("error", "success");
  els.tardinessUploadMessage.classList.add("hidden");
  els.submitTardinessUploadButton.disabled = true;

  if (!file) {
    state.readingTardinessUpload = false;
    updateCrudControls();
    updateRefreshButton();
    return;
  }
  if (!file.name.toLowerCase().endsWith(".xlsx")) {
    els.tardinessUploadMessage.textContent =
      "Choose an Excel workbook with the .xlsx extension.";
    els.tardinessUploadMessage.classList.remove("hidden", "success");
    els.tardinessUploadMessage.classList.add("error");
    state.readingTardinessUpload = false;
    updateCrudControls();
    updateRefreshButton();
    return;
  }
  if (!file.size || file.size > MAX_MIKA_UPLOAD_FILE_BYTES) {
    els.tardinessUploadMessage.textContent = file.size
      ? "The workbook must be 10 MB or smaller."
      : "The selected workbook is empty.";
    els.tardinessUploadMessage.classList.remove("hidden", "success");
    els.tardinessUploadMessage.classList.add("error");
    state.readingTardinessUpload = false;
    updateCrudControls();
    updateRefreshButton();
    return;
  }

  state.readingTardinessUpload = true;
  els.tardinessUploadRowCount.textContent = "Reading workbook...";
  els.tardinessUploadRowCount.classList.remove("hidden");
  updateCrudControls();
  updateRefreshButton();
  try {
    const rows = await parseTardinessUploadFile(file);
    if (readToken !== state.tardinessUploadReadToken) return;
    const employeeCodes = [...new Set(rows.map((row) => row.empcode))];
    els.tardinessUploadRowCount.textContent =
      `Checking ${employeeCodes.length} employee codes in one request...`;
    const lookup = await api("tardinessEmployeesLookup", {
      sheetName: state.sheetName,
      empCodes: employeeCodes,
    });
    if (readToken !== state.tardinessUploadReadToken) return;
    if (
      !lookup?.employees ||
      typeof lookup.employees !== "object" ||
      Array.isArray(lookup.employees)
    ) {
      throw new Error("Employee lookup returned an invalid response.");
    }

    const errors = [];
    rows.forEach((row) => {
      const result = Object.prototype.hasOwnProperty.call(
        lookup.employees,
        row.empcode,
      )
        ? lookup.employees[row.empcode]
        : null;
      if (!result) {
        errors.push(
          `Excel row ${row.excelRowNumber} (${row.empcode}): no employee lookup result was returned.`,
        );
        return;
      }
      if (!result.found) {
        errors.push(
          `Excel row ${row.excelRowNumber} (${row.empcode}): employee code was not found.`,
        );
        return;
      }
      const employee = result.employee || {};
      const missingFields = result.missingFields || [];
      if (
        !employee.fullname || !employee.sectionbldg || !employee.position ||
        missingFields.length
      ) {
        errors.push(
          `Excel row ${row.excelRowNumber} (${row.empcode}): employee lookup is missing ${missingFields.join(", ") || "required details"}.`,
        );
        return;
      }
      if (normalizeHeader(row.excelName) !== normalizeHeader(employee.fullname)) {
        errors.push(
          `Excel row ${row.excelRowNumber} (${row.empcode}): Excel name "${row.excelName}" does not match the employee record "${employee.fullname}".`,
        );
        return;
      }
      row.fullname = employee.fullname;
      row.sectionbldg = employee.sectionbldg;
      row.position = employee.position;
    });
    if (errors.length) {
      els.tardinessUploadRowCount.textContent =
        `${rows.length} rows read; employee records need attention. No rows will be imported.`;
      els.tardinessUploadMessage.textContent = errors.slice(0, 10).join(" ") +
        (errors.length > 10 ? ` ${errors.length - 10} more employee issues.` : "");
      els.tardinessUploadMessage.classList.remove("hidden", "success");
      els.tardinessUploadMessage.classList.add("error");
      return;
    }
    state.tardinessUploadRows = rows;
    const monitoringLabel = getMonitoringLabel().toLowerCase();
    els.tardinessUploadRowCount.textContent =
      `${rows.length} ${monitoringLabel} ${
        rows.length === 1 ? "entry" : "entries"
      } ready. Employee details match the current records.`;
    els.tardinessUploadMessage.textContent = isAbsentMonitoringDashboard()
      ? "WEEK and absence-specific values will be imported from Excel as provided. Occurrence numbers will be recalculated from the current sheet."
      : "WEEK values will be imported from Excel as provided. Transfer to IDR will be set to NO for all imported entries.";
    els.tardinessUploadMessage.classList.remove("hidden", "error");
    els.tardinessUploadMessage.classList.add("success");
  } catch (error) {
    if (readToken !== state.tardinessUploadReadToken) return;
    els.tardinessUploadRowCount.textContent = "";
    els.tardinessUploadRowCount.classList.add("hidden");
    const errorMessage = error.message || "Could not read the Excel workbook.";
    els.tardinessUploadMessage.textContent =
      /quota exceeded|read requests per minute/i.test(errorMessage)
        ? `Google Sheets is temporarily limiting employee lookups. No rows were imported. Wait a minute, then close and reopen this dialog to retry. Details: ${errorMessage}`
        : errorMessage;
    els.tardinessUploadMessage.classList.remove("hidden", "success");
    els.tardinessUploadMessage.classList.add("error");
  } finally {
    if (readToken === state.tardinessUploadReadToken) {
      state.readingTardinessUpload = false;
      els.submitTardinessUploadButton.disabled =
        !state.tardinessUploadRows || state.savingTardinessUpload ||
        state.validatingTardinessUpload;
      updateCrudControls();
      updateRefreshButton();
    }
  }
}

async function validateTardinessUpload(event) {
  event.preventDefault();
  if (
    state.savingTardinessUpload || state.readingTardinessUpload ||
    state.validatingTardinessUpload
  ) return;
  const rows = state.tardinessUploadRows;
  if (!rows || !els.tardinessUploadFile.files[0]) {
    els.tardinessUploadMessage.textContent =
      "Choose a valid .xlsx workbook and wait for employee checks to finish.";
    els.tardinessUploadMessage.classList.remove("hidden", "success");
    els.tardinessUploadMessage.classList.add("error");
    return;
  }

  const sheetName = state.sheetName;
  const dataLoadId = state.dataLoadId;
  const readToken = state.tardinessUploadReadToken;
  state.validatingTardinessUpload = true;
  els.tardinessUploadFile.disabled = true;
  els.closeTardinessUploadButton.disabled = true;
  els.cancelTardinessUploadButton.disabled = true;
  els.submitTardinessUploadButton.disabled = true;
  els.submitTardinessUploadButton.textContent = "Validating...";
  els.tardinessUploadMessage.textContent =
    "Checking uploaded entries against the current system data...";
  els.tardinessUploadMessage.classList.remove("hidden", "error", "success");
  updateCrudControls();
  updateRefreshButton();
  try {
    const systemData = await api("values", { sheetName });
    if (
      readToken !== state.tardinessUploadReadToken ||
      dataLoadId !== state.dataLoadId ||
      sheetName !== state.sheetName ||
      !els.tardinessUploadDialog.open
    ) return;
    state.tardinessUploadDuplicates = isAbsentMonitoringDashboard()
      ? findAbsentUploadDuplicates(
        rows,
        systemData.values || [],
        systemData.rawValues || [],
      )
      : findTardinessUploadDuplicates(
        rows,
        systemData.values || [],
        systemData.rawValues || [],
      );
    renderTardinessUploadDuplicateReview();
    els.tardinessUploadDuplicateDialog.showModal();
  } catch (error) {
    if (readToken !== state.tardinessUploadReadToken) return;
    els.tardinessUploadMessage.textContent =
      error.message || "Could not validate uploaded entries.";
    els.tardinessUploadMessage.classList.remove("hidden", "success");
    els.tardinessUploadMessage.classList.add("error");
  } finally {
    state.validatingTardinessUpload = false;
    els.tardinessUploadFile.disabled = false;
    els.closeTardinessUploadButton.disabled = false;
    els.cancelTardinessUploadButton.disabled = false;
    els.submitTardinessUploadButton.disabled =
      !state.tardinessUploadRows || state.savingTardinessUpload;
    els.submitTardinessUploadButton.textContent = "Validate";
    updateCrudControls();
    updateRefreshButton();
  }
}

async function saveTardinessUpload() {
  if (
    state.savingTardinessUpload || state.readingTardinessUpload ||
    state.validatingTardinessUpload || !els.tardinessUploadDialog.open ||
    !els.tardinessUploadDuplicateDialog.open
  ) return;
  const uploadRows = state.tardinessUploadRows;
  if (!Array.isArray(uploadRows)) {
    toast("Validate the Excel workbook before uploading entries.");
    return;
  }
  const selectedDuplicateCount = state.tardinessUploadDuplicates.filter(
    (duplicate) => duplicate.selected,
  ).length;
  const rows = getTardinessUploadRowsToImport(
    uploadRows,
    state.tardinessUploadDuplicates,
  );
  if (!rows.length) {
    updateTardinessDuplicateUploadButton();
    return;
  }
  if (selectedDuplicateCount) {
    const isAbsentEntry = isAbsentMonitoringDashboard();
    const confirmed = await confirmModal(
      `${selectedDuplicateCount} matching ${
        selectedDuplicateCount === 1 ? "entry is" : "entries are"
      } selected, but matching entries will not be uploaded. Only the ${
        rows.length
      } non-${isAbsentEntry ? "matching" : "duplicate"} ${
        rows.length === 1 ? "entry will" : "entries will"
      } be imported. Continue?`,
    );
    if (!confirmed) return;
  }
  const sheetName = state.sheetName;
  const dataLoadId = state.dataLoadId;
  state.savingTardinessUpload = true;
  els.tardinessUploadFile.disabled = true;
  els.closeTardinessUploadButton.disabled = true;
  els.cancelTardinessUploadButton.disabled = true;
  els.uploadSelectedTardinessRowsButton.disabled = true;
  els.uploadSelectedTardinessRowsButton.textContent = "Importing...";
  els.tardinessUploadMessage.textContent = "Adding entries to the sheet...";
  els.tardinessUploadMessage.classList.remove("hidden", "error", "success");
  els.tardinessUploadDuplicateDialog.close();
  updateCrudControls();
  updateRefreshButton();
  try {
    const isAbsentEntry = isAbsentMonitoringDashboard();
    const entries = rows.map((row) => ({
      changes: isAbsentEntry
        ? [
          { field: "week", value: row.week },
          { field: "date", value: row.date },
          { field: "empcode", value: row.empcode },
          { field: "fullname", value: row.fullname },
          { field: "sectionbldg", value: row.sectionbldg },
          { field: "position", value: row.position },
          { field: "relievers", value: row.relievers },
          { field: "specificreasonofabsent", value: row.specificreasonofabsent },
          { field: "typeofleave", value: row.typeofleave },
          { field: "withinformtocoordinator", value: row.withinformtocoordinator },
          { field: "withleaveform", value: row.withleaveform },
          { field: "transfertoidr", value: row.transfertoidr },
          { field: "remarks", value: row.remarks },
        ]
        : [
          { field: "week", value: row.week },
          { field: "date", value: row.date },
          { field: "empcode", value: row.empcode },
          { field: "fullname", value: row.fullname },
          { field: "sectionbldg", value: row.sectionbldg },
          { field: "position", value: row.position },
          { field: "timein", value: row.timein },
          { field: "lateperminute", value: row.lateperminute },
          { field: "label", value: row.label },
          { field: "transfertoidr", value: "NO" },
        ],
    }));
    const result = await api("monitoringRowsImport", {
      sheetName,
      entries,
    });
    const refreshed = await loadSheetData(dataLoadId);
    showTardinessUploadSuccess(rows, result.addedRows, refreshed);
    els.tardinessUploadDialog.close();
  } catch (error) {
    els.tardinessUploadMessage.textContent =
      error.message ||
      `Could not import the ${getMonitoringLabel().toLowerCase()} entries.`;
    els.tardinessUploadMessage.classList.remove("hidden", "success");
    els.tardinessUploadMessage.classList.add("error");
  } finally {
    state.savingTardinessUpload = false;
    els.tardinessUploadFile.disabled = false;
    els.closeTardinessUploadButton.disabled = false;
    els.cancelTardinessUploadButton.disabled = false;
    els.submitTardinessUploadButton.disabled = !state.tardinessUploadRows;
    els.submitTardinessUploadButton.textContent = "Validate";
    updateTardinessDuplicateUploadButton();
    updateCrudControls();
    updateRefreshButton();
    applyPendingAppUpdate();
  }
}

function setTardinessBackupProgress(percent, message) {
  const boundedPercent = Math.max(0, Math.min(100, Number(percent) || 0));
  els.tardinessBackupProgressBar.style.width = `${boundedPercent}%`;
  els.tardinessBackupProgressPercent.textContent = `${boundedPercent}%`;
  els.tardinessBackupProgressTrack.setAttribute("aria-valuenow", String(boundedPercent));
  els.tardinessBackupProgressMessage.textContent = message;
}

async function backupTardinessData() {
  const isAttendanceBackup = isAttendanceDashboard();
  const isAbsentSnapshot = isAbsentMonitoringDashboard();
  if (
    state.profile?.role !== "master_admin" ||
    (!isTardinessSummaryDashboard() && !isAttendanceBackup) ||
    state.tardinessArchiveMode ||
    state.savingTardinessBackup || state.loadingTardinessArchives ||
    state.savingTardinessUpload || state.savingTardinessEntry ||
    state.savingTardinessRow || state.savingAbsentDetails ||
    state.savingRow || state.isRefreshing
  ) return;
  const archiveRows = isAbsentSnapshot
    ? getAbsentAttendanceArchiveRows()
    : state.rows;
  const recordCount = isAttendanceBackup
    ? Number(state.headers.length > 0)
    : archiveRows.length;
  const monitoringLabel = isAttendanceBackup
    ? "Attendance Monitoring"
    : getMonitoringLabel();
  if (!recordCount) {
    toast(`There are no ${monitoringLabel} entries to back up.`);
    return;
  }
  const spreadsheetId = state.spreadsheetId;
  const sheetName = state.sheetName;
  const dataLoadId = state.dataLoadId;
  state.savingTardinessBackup = true;
  updateCrudControls();
  updateRefreshButton();
  els.tardinessBackupProgressDialog.querySelector(".eyebrow").textContent =
    isAttendanceBackup
      ? "Attendance monitoring"
      : `${getMonitoringLabel()} monitoring`;
  setTardinessBackupProgress(5, "Preparing the secure Google Drive backup...");
  els.tardinessBackupProgressDialog.showModal();
  try {
    setTardinessBackupProgress(30, "Preparing the backup...");
    if (
      state.spreadsheetId !== spreadsheetId ||
      state.sheetName !== sheetName ||
      state.dataLoadId !== dataLoadId
    ) return;
    setTardinessBackupProgress(
      55,
      isAbsentSnapshot
        ? "Saving the Attendance-derived snapshot..."
        : isAttendanceBackup
        ? "Copying and verifying the Attendance sheet..."
        : "Copying and verifying the backup...",
    );
    const result = isAbsentSnapshot
      ? await api("absentArchiveCreate", {
        sheetName,
        rows: archiveRows,
      })
      : isAttendanceBackup
      ? await api("attendanceArchiveCreate", { sheetName })
      : await api("tardinessArchiveCreate", { sheetName });
    let refreshed = true;
    if (!isAbsentSnapshot) {
      setTardinessBackupProgress(85, "Refreshing and clearing the current table...");
      refreshed = await loadSheetData(dataLoadId);
    } else {
      setTardinessBackupProgress(85, "Verifying the archive snapshot...");
    }
    setTardinessBackupProgress(100, "Backup complete.");
    await new Promise((resolve) => setTimeout(resolve, 600));
    if (els.tardinessBackupProgressDialog.open) {
      els.tardinessBackupProgressDialog.close();
    }
    toast(isAbsentSnapshot
      ? `${result.archivedRows} absent records were backed up as "${result.archiveName}". Attendance was not changed.`
      : isAttendanceBackup
      ? `${result.archivedRows} Attendance employee rows were backed up as "${result.archiveName}" in Google Drive. Dated attendance entries were cleared; employee information and headers were kept.`
      : refreshed
      ? `${result.archivedRows} entries were backed up as "${result.archiveName}" in Google Drive, and the current table was cleared.`
      : `Backup "${result.archiveName}" was saved and the current table was cleared, but the table could not refresh. Use Refresh to reload it.`);
  } catch (error) {
    if (els.tardinessBackupProgressDialog.open) {
      els.tardinessBackupProgressDialog.close();
    }
    toast(error.message || (
      isAbsentSnapshot
        ? "Could not back up the absent records."
        : `Could not back up and clear the ${monitoringLabel} table.`
    ));
  } finally {
    state.savingTardinessBackup = false;
    updateCrudControls();
    updateRefreshButton();
    applyPendingAppUpdate();
  }
}

async function updateMikaUploadPreview() {
  const readToken = ++state.mikaUploadReadToken;
  const file = els.mikaUploadFile.files[0];
  state.mikaUploadRows = null;
  els.mikaUploadFileName.textContent = file
    ? file.name
    : "No file selected.";
  els.mikaUploadRowCount.textContent = "";
  els.mikaUploadRowCount.classList.add("hidden");
  els.mikaUploadMessage.textContent = "";
  els.mikaUploadMessage.classList.remove("error", "success");
  els.mikaUploadMessage.classList.add("hidden");
  els.submitMikaUploadButton.disabled = true;

  if (!file) {
    state.readingMikaUpload = false;
    updateCrudControls();
    return;
  }
  if (!file.name.toLowerCase().endsWith(".xlsx")) {
    els.mikaUploadMessage.textContent = "Choose an Excel workbook with the .xlsx extension.";
    els.mikaUploadMessage.classList.remove("hidden", "success");
    els.mikaUploadMessage.classList.add("error");
    state.readingMikaUpload = false;
    updateCrudControls();
    return;
  }
  if (!file.size || file.size > MAX_MIKA_UPLOAD_FILE_BYTES) {
    els.mikaUploadMessage.textContent = file.size
      ? "The workbook must be 10 MB or smaller."
      : "The selected workbook is empty.";
    els.mikaUploadMessage.classList.remove("hidden", "success");
    els.mikaUploadMessage.classList.add("error");
    state.readingMikaUpload = false;
    updateCrudControls();
    return;
  }

  state.readingMikaUpload = true;
  els.mikaUploadRowCount.textContent = "Reading workbook...";
  els.mikaUploadRowCount.classList.remove("hidden");
  updateCrudControls();
  try {
    const rows = await parseMikaUploadFile(file);
    if (readToken !== state.mikaUploadReadToken) return;
    state.mikaUploadRows = rows;
    els.mikaUploadRowCount.textContent =
      `${rows.length} employee ${rows.length === 1 ? "row" : "rows"} ready to upload.`;
  } catch (error) {
    if (readToken !== state.mikaUploadReadToken) return;
    els.mikaUploadRowCount.textContent = "";
    els.mikaUploadRowCount.classList.add("hidden");
    els.mikaUploadMessage.textContent = error.message ||
      "Could not read the Excel workbook.";
    els.mikaUploadMessage.classList.remove("hidden", "success");
    els.mikaUploadMessage.classList.add("error");
  } finally {
    if (readToken === state.mikaUploadReadToken) {
      state.readingMikaUpload = false;
      els.submitMikaUploadButton.disabled =
        !state.mikaUploadRows || state.savingMikaUpload;
      updateCrudControls();
    }
  }
}

async function saveMikaUpload(event) {
  event.preventDefault();
  if (state.savingMikaUpload || state.readingMikaUpload) return;

  const rows = state.mikaUploadRows;
  const file = els.mikaUploadFile.files[0];
  if (!rows || !file) {
    els.mikaUploadMessage.textContent = "Choose a valid .xlsx workbook first.";
    els.mikaUploadMessage.classList.remove("hidden", "success");
    els.mikaUploadMessage.classList.add("error");
    return;
  }

  const confirmed = await confirmModal(
    `Upload "${file.name}" and replace the existing data in MIKA!A3:F with ${rows.length} employee rows? Rows 1–2 and formatting will be preserved.`,
  );
  if (!confirmed || !els.mikaUploadDialog.open) return;

  state.savingMikaUpload = true;
  els.mikaUploadFile.disabled = true;
  els.closeMikaUploadButton.disabled = true;
  els.cancelMikaUploadButton.disabled = true;
  els.submitMikaUploadButton.disabled = true;
  els.submitMikaUploadButton.textContent = "Uploading...";
  els.mikaUploadMessage.textContent = "Replacing MIKA data...";
  els.mikaUploadMessage.classList.remove("hidden", "error", "success");
  try {
    const result = await api("mikaDataReplace", {
      sheetName: state.sheetName,
      rows,
    });
    els.mikaUploadDialog.close();
    toast(
      `${result.updatedRows} employee ${
        result.updatedRows === 1 ? "row was" : "rows were"
      } uploaded to MIKA.`,
    );
  } catch (error) {
    els.mikaUploadMessage.textContent =
      error.message || "Could not replace the MIKA data.";
    els.mikaUploadMessage.classList.remove("hidden", "success");
    els.mikaUploadMessage.classList.add("error");
  } finally {
    state.savingMikaUpload = false;
    els.mikaUploadFile.disabled = false;
    els.closeMikaUploadButton.disabled = false;
    els.cancelMikaUploadButton.disabled = false;
    els.submitMikaUploadButton.textContent = "Upload and replace";
    if (els.mikaUploadDialog.open) {
      els.submitMikaUploadButton.disabled = !state.mikaUploadRows;
    }
    updateCrudControls();
    applyPendingAppUpdate();
  }
}

async function openRowDialog(rowIndex = null, masterlistMode = "active") {
  const isMasterlist = isMasterlistTemplateSheet();
  const isIdrEntry = isIdrSheet() && rowIndex === null;
  const isLeaveMonitoring = isLeaveMonitoringSheet();
  const isPlantillaCrossTraining = isManningCrossTrainingSheet();
  const isPlantillaAttendanceReliever = isManningAttendanceRelieverSheet();
  const isEditing = Number.isInteger(rowIndex);
  const isMasterlistEntry = isMasterlist && !isEditing;
  const isMasterlistInactiveEdit = isMasterlist && isEditing &&
    masterlistMode === "inactive";
  const isMasterlistEdit = isMasterlist && isEditing && !isMasterlistInactiveEdit;
  if (
    !canEditManningRows() &&
    !isMasterlistEntry &&
    !isMasterlistEdit &&
    !isMasterlistInactiveEdit &&
    !isIdrEntry &&
    !isLeaveMonitoring
  ) {
    toast("Adding entries is only available on supported editable dashboards.");
    return;
  }
  if (!state.headers.length || state.openingRow || state.savingRow) {
    if (!state.headers.length) toast("Load a sheet with a header row before adding data.");
    return;
  }
  const row = isEditing ? state.rows[rowIndex] : [];
  if (isEditing && !row) return;

  const empCodeColumns = isIdrEntry
    ? []
    : state.headers
      .map((header, index) => normalizeHeader(header) === "empcode" ? index : -1)
      .filter((index) => index >= 0);
  if (!isIdrEntry && empCodeColumns.length !== 1) {
    toast(isLeaveMonitoring
      ? "The LEAVE MONITORING tab must contain exactly one EMPCODE column."
      : isMasterlist
      ? "The MASTERLIST TEMPLATE sheet must contain exactly one EMPCODE column."
      : isPlantillaAttendanceReliever
      ? "The ATTENDANCE RELIEVER tab must contain exactly one EMPCODE column."
      : "The MANNING tab must contain exactly one EMPCODE column.");
    return;
  }
  const empCodeIndex = empCodeColumns[0] ?? -1;
  const empCode = isEditing ? String(row[empCodeIndex] ?? "").trim() : "";
  if (isEditing && !empCode) {
    toast("This row has no EMPCODE. Refresh the table and try again.");
    return;
  }

  clearTimeout(state.rowEmployeeLookupTimer);
  state.rowEmployeeLookupRequest += 1;
  state.editingEmpCode = isEditing ? empCode : null;
  state.editingRowSnapshot = isEditing
    ? row.map((value) => String(value ?? ""))
    : null;
  state.editingRowNumber = isEditing ? state.rowNumbers[rowIndex] : null;
  state.masterlistEditMode = isMasterlistInactiveEdit
    ? "inactive"
    : isMasterlistEdit
    ? "active"
    : null;
  state.openingRow = true;
  updateCrudControls();
  els.rowDialog.classList.toggle("masterlist-entry-dialog", isMasterlist);
  els.rowDialog.classList.toggle("idr-entry-dialog", isIdrEntry);
  els.rowAddHeader.classList.toggle("hidden", isEditing);
  els.rowEditHeader.classList.toggle("hidden", !isEditing);
  els.rowDialogTitle.textContent = isEditing
    ? isLeaveMonitoring
      ? "Edit leave entry"
      : isMasterlistInactiveEdit
      ? "Edit inactive details"
      : isMasterlistEdit
      ? "Edit Masterlist entry"
      : "Edit employee"
    : isMasterlistEntry
    ? "Add new entry"
    : isIdrEntry
    ? "Add new entry"
    : isLeaveMonitoring
    ? "Add leave entry"
    : "Add employee";
  if (isEditing) {
    const fullNameIndex = state.headers.findIndex((header) => normalizeHeader(header) === "fullname");
    const fullName = fullNameIndex >= 0 ? String(row[fullNameIndex] ?? "").trim() : "";
    els.rowEmployeeName.textContent = fullName || "Employee details";
    els.rowEmployeeAvatar.textContent = fullName
      .split(/\s+/)
      .filter(Boolean)
      .slice(0, 2)
      .map((part) => part.charAt(0).toUpperCase())
      .join("") || "?";
    els.rowEmployeeCode.textContent = `Employee code: ${empCode}`;
  }
  els.rowHelp.textContent = isLeaveMonitoring
    ? "Enter an EMPCODE to fill in the employee details."
    : !isEditing && isManningSheet()
    ? "Enter an EMPCODE to look up the FULL NAME from MIKA."
    : !isEditing && isMasterlistEntry
    ? "Fill in the employee fields below."
    : isIdrEntry
    ? "Month is filled from the offense/incident date."
    : "";
  els.saveRowButton.textContent = isEditing
    ? "Save changes"
    : isMasterlistEntry || isIdrEntry || isLeaveMonitoring
    ? "Add entry"
    : "Add employee";
  els.saveRowButton.disabled = true;
  els.rowMessage.textContent = isEditing
    ? ""
    : isLeaveMonitoring
    ? "Enter an EMPCODE to load employee details."
    : isMasterlistEntry
    ? "Loading Masterlist fields..."
    : "Loading dropdown values...";
  els.rowMessage.classList.remove("error");
  els.rowMessage.classList.remove("hidden");
  els.rowFields.replaceChildren();
  els.rowDialog.showModal();

  try {
    let options = { areaAssignments: [], positions: [] };
    let headers = state.headers;
    if (isMasterlistEntry) {
      const result = await api("masterlistFields", {
        sheetName: state.sheetName,
      });
      headers = result.headers;
    } else if (isPlantillaAttendanceReliever) {
      options = {
        areaAssignments: state.manningReferenceAreaOptions,
        positions: state.manningReferencePositionOptions,
      };
    } else if (isIdrEntry) {
      renderIdrEntryFields(headers);
    } else if (
      !isLeaveMonitoring &&
      !isEditing &&
      !isPlantillaCrossTraining
    ) {
      options = await api("options");
    }
    const physicalRowNumber = isEditing ? state.rowNumbers[rowIndex] : null;
    const rawRow = Number.isInteger(physicalRowNumber)
      ? state.rawRows[physicalRowNumber - 1] || []
      : [];
    const masterlistMode = isMasterlistEntry
      ? "entry"
      : isMasterlistInactiveEdit
      ? "inactive"
      : isMasterlistEdit
      ? "edit"
      : "";
    if (isLeaveMonitoring) {
      renderLeaveMonitoringFields(row, rawRow, isEditing);
    } else if (isPlantillaCrossTraining) {
      const formRow = isEditing ? [...row] : [];
      if (isEditing) {
        const empCode = String(row[empCodeIndex] ?? "").trim().toUpperCase();
        const referenceEmployee = state.manningReferenceEmployees.get(empCode);
        const areaIndex = state.headers.findIndex((header) =>
          ["areaassignmentsection", "areaassignment", "area", "section"]
            .includes(normalizeHeader(header))
        );
        const positionIndex = state.headers.findIndex((header) =>
          normalizeHeader(header) === "position"
        );
        if (
          referenceEmployee &&
          areaIndex >= 0 &&
          !String(formRow[areaIndex] ?? "").trim()
        ) {
          formRow[areaIndex] = referenceEmployee.area;
        }
        if (
          referenceEmployee &&
          positionIndex >= 0 &&
          !String(formRow[positionIndex] ?? "").trim()
        ) {
          formRow[positionIndex] = referenceEmployee.position;
        }
      }
      renderPlantillaCrossTrainingFields(formRow, isEditing);
    } else if (isPlantillaAttendanceReliever) {
      renderPlantillaAttendanceRelieverFields(row, isEditing, options);
    } else if (!isIdrEntry) {
      renderEmployeeFields(row, rawRow, options, isEditing, headers, masterlistMode);
    }
    els.rowMessage.textContent = "";
    els.rowMessage.classList.add("hidden");
    els.saveRowButton.disabled = false;
    els.rowFields.querySelector("[data-field]")?.focus();
  } catch (error) {
    els.rowMessage.textContent = error.message ||
      (isMasterlist
        ? "Could not load Masterlist fields."
        : "Could not load dropdown values.");
    els.rowMessage.classList.add("error");
    els.rowMessage.classList.remove("hidden");
  } finally {
    state.openingRow = false;
    updateCrudControls();
  }
}

function renderIdrEntryFields(headers = state.headers) {
  const fieldControls = new Map();
  IDR_ENTRY_FIELDS.forEach((field) => {
    const index = field.aliases
      .map((alias) =>
        headers.findIndex((header) =>
          normalizeHeader(header) === normalizeHeader(alias)
        )
      )
      .find((match) => match >= 0) ?? -1;
    if (index < 0) {
      throw new Error(`The IDR sheet is missing the "${field.label}" column.`);
    }

    const label = document.createElement("label");
    label.textContent = field.label;
    let control;
    if (field.type === "dropdown") {
      control = createSelectControl(
        getDashboardDropdownOptionValues(
          field.field,
          IDR_DROPDOWN_OPTIONS[field.field] || [],
        ),
        "",
        `Select ${field.label}`,
        false,
        field.field,
      );
    } else if (field.type === "textarea") {
      control = document.createElement("textarea");
      control.rows = 3;
      control.maxLength = 5000;
    } else {
      control = document.createElement("input");
      control.type = field.type === "date"
        ? "date"
        : field.type === "number"
        ? "number"
        : "text";
      if (field.type === "number") {
        control.min = "0";
        control.step = "1";
      }
      if (field.field === "emploc") {
        control.placeholder = "Enter EMPLOC to fill name, area and position";
      }
      if (field.type === "month") {
        control.readOnly = true;
        control.setAttribute("aria-readonly", "true");
      } else if (field.type !== "date") {
        control.maxLength = 5000;
      }
    }
    control.autocomplete = "off";
    control.name = `idr-${field.field}`;
    control.dataset.field = field.field;
    control.dataset.originalValue = "";
    control.required = true;
    const managedDropdown = field.field === "area" || field.field === "position";
    label.appendChild(
      control instanceof HTMLInputElement && control.type === "date"
        ? attachFormattedDatePicker(control, field.label)
        : managedDropdown
        ? addDropdownOptionEditor(control, field.field, field.label)
        : control,
    );
    els.rowFields.appendChild(label);
    fieldControls.set(field.field, control);
  });

  const offenseDate = fieldControls.get("offensedate");
  const month = fieldControls.get("month");
  offenseDate.addEventListener("input", () => {
    const monthNumber = Number(offenseDate.value.slice(5, 7));
    month.value = IDR_MONTH_NAMES[monthNumber - 1] || "";
  });
}

function renderEmployeeFields(
  row,
  rawRow,
  options,
  isEditing,
  headers = state.headers,
  masterlistMode = "",
) {
  const statusOptions = ["ACTIVE", "INACTIVE", "AWOL"];
  const postingOptions = ["POSTING", "NON-POSTING"];
  const isMasterlistEntry = masterlistMode === "entry";
  const isMasterlistEdit = masterlistMode === "edit";
  const isMasterlistInactiveEdit = masterlistMode === "inactive";
  const isMasterlistForm = isMasterlistEntry || isMasterlistEdit ||
    isMasterlistInactiveEdit;
  const manningAddFields = new Set(
    MANNING_NEW_ENTRY_FIELDS.map(({ field }) => field),
  );
  const editFields = new Set(["status", "lastday", "coorremarks"]);
  let formColumns = headers.map((header, index) => ({ header, index }));
  if (isMasterlistEntry) {
    formColumns = MASTERLIST_NEW_ENTRY_FIELDS.map(({ label, aliases }) => {
      const index = aliases
        .map((alias) =>
          headers.findIndex((header) => normalizeHeader(header) === alias)
        )
        .find((match) => match >= 0) ?? -1;
      if (index < 0) {
        throw new Error(`The MASTERLIST TEMPLATE sheet is missing the ${label} column.`);
      }
      return { header: headers[index], index };
    });
  } else if (isMasterlistEdit) {
    const editableFields = new Set(
      MASTERLIST_EDIT_FIELDS.flat().map(normalizeHeader),
    );
    const readOnlyFields = new Set(
      MASTERLIST_READ_ONLY_EDIT_FIELDS.map(normalizeHeader),
    );
    formColumns = formColumns.filter(({ header, index }) =>
      editableFields.has(normalizeHeader(header)) ||
      index === MASTERLIST_STATUS_COLUMN_INDEX ||
      readOnlyFields.has(normalizeHeader(header))
    );
  } else if (isMasterlistInactiveEdit) {
    formColumns = MASTERLIST_INACTIVE_EDIT_FIELDS.map(({ label, aliases }) => {
      const index = aliases
        .map((alias) =>
          headers.findIndex((header) => normalizeHeader(header) === alias)
        )
        .find((match) => match >= 0) ?? -1;
      if (index < 0) {
        throw new Error(`The MASTERLIST TEMPLATE sheet is missing the ${label} column.`);
      }
      return { header: headers[index], index };
    });
    const readOnlyFields = new Set(
      MASTERLIST_READ_ONLY_EDIT_FIELDS.map(normalizeHeader),
    );
    formColumns.push(
      ...headers.flatMap((header, index) =>
        readOnlyFields.has(normalizeHeader(header))
          ? [{ header, index }]
          : []
      ),
    );
  } else if (!isEditing && isManningSheet()) {
    formColumns = MANNING_NEW_ENTRY_FIELDS.map(({ label, aliases }) => {
      const index = aliases
        .map((alias) =>
          headers.findIndex((header) => normalizeHeader(header) === alias)
        )
        .find((match) => match >= 0) ?? -1;
      if (index < 0) {
        throw new Error(`The MANNING tab is missing the ${label} column.`);
      }
      return { header: headers[index], index };
    });
  }

  const getManningField = (header) =>
    MANNING_NEW_ENTRY_FIELDS.find(({ aliases }) =>
      aliases.includes(normalizeHeader(header))
    )?.field;
  const hasFullNameField = formColumns.some(({ header }) =>
    editableFieldName(header) === "fullname" ||
    getManningField(header) === "fullname"
  );
  formColumns.forEach(({ header, index }) => {
    const field = isMasterlistForm
      ? normalizeHeader(header)
      : !isEditing && isManningSheet()
      ? getManningField(header) || editableFieldName(header)
      : editableFieldName(header);
    const isReadOnlyMasterlistField =
      (isMasterlistEdit || isMasterlistInactiveEdit) &&
      MASTERLIST_READ_ONLY_EDIT_FIELDS.some((item) =>
        normalizeHeader(item) === field
      );
    if (!isMasterlistForm && (isEditing ? !editFields.has(field) : !manningAddFields.has(field))) {
      return;
    }
    const currentValue = String(row[index] ?? "");
    const label = document.createElement("label");
    label.textContent = header || `Column ${index + 1}`;
    let control;
    let dropdownOptionField = field;

    if (field === "empcode") {
      control = document.createElement("input");
      control.type = "text";
      control.maxLength = 100;
      control.required = true;
      control.value = currentValue;
    } else if (!isMasterlistForm && field === "fullname") {
      control = document.createElement("input");
      control.type = "text";
      control.value = currentValue;
      control.readOnly = true;
      control.required = true;
      control.setAttribute("aria-readonly", "true");
    } else if (
      isMasterlistForm &&
      ["area", "areaassignmentsection", "areaassignment", "section"].includes(field)
    ) {
      dropdownOptionField = "area";
      control = createSelectControl(
        getDashboardDropdownOptionValues("area", MASTERLIST_AREA_OPTIONS),
        currentValue.trim().toUpperCase(),
        "Select area",
        true,
        "area",
      );
    } else if (isMasterlistForm && field === "position") {
      dropdownOptionField = "position";
      control = createSelectControl(
        getDashboardDropdownOptionValues(
          "position",
          MASTERLIST_POSITION_OPTIONS,
        ),
        currentValue.trim().toUpperCase(),
        "Select position",
        true,
        "position",
      );
    } else if (
      isMasterlistForm &&
      (
        MASTERLIST_RECORD_STATUS_FIELDS.has(field) ||
        (isMasterlistEdit && index === MASTERLIST_STATUS_COLUMN_INDEX)
      )
    ) {
      const currentStatus = currentValue.trim().toUpperCase();
      const selectedStatus = MASTERLIST_RECORD_STATUS_OPTIONS.includes(
        currentStatus,
      )
        ? currentStatus
        : "";
      control = createSelectControl(
        MASTERLIST_RECORD_STATUS_OPTIONS,
        selectedStatus,
        "Select status",
        true,
      );
      control.required = isMasterlistEdit;
    } else if (
      isMasterlistForm &&
      ["empstatus", "employeestatus", "employmentstatus"].includes(field)
    ) {
      const currentStatus = currentValue.trim().toUpperCase();
      const statusOptions = getDashboardDropdownOptionValues(
        field,
        MASTERLIST_EMP_STATUS_OPTIONS,
      );
      const selectedStatus = statusOptions.includes(currentStatus)
        ? currentStatus
        : "";
      control = createSelectControl(
        statusOptions,
        selectedStatus,
        "Select employee status",
        true,
        field,
      );
      control.required = isMasterlistEdit;
    } else if (
      !isMasterlistForm &&
      ["empstatus", "employeestatus", "employmentstatus"].includes(field)
    ) {
      const statusValues = getDashboardDropdownOptionValues(
        "empstatus",
        MANNING_EMP_STATUS_OPTIONS,
      );
      control = createSelectControl(
        statusValues,
        currentValue.trim().toUpperCase(),
        "Select employee status",
        true,
        "empstatus",
      );
      dropdownOptionField = "empstatus";
    } else if (!isMasterlistForm && field === "sex") {
      control = createSelectControl(
        getDashboardDropdownOptionValues("sex", MANNING_SEX_OPTIONS),
        currentValue.trim().toUpperCase(),
        "Select sex",
        true,
        "sex",
      );
    } else if (!isMasterlistForm && field === "civilstat") {
      control = createSelectControl(
        getDashboardDropdownOptionValues(
          "civilstat",
          MANNING_CIVIL_STATUS_OPTIONS,
        ),
        currentValue.trim().toUpperCase(),
        "Select civil status",
        true,
        "civilstat",
      );
    } else if (isMasterlistForm) {
      control = document.createElement("input");
      control.type = field.includes("date") ||
          ["birthday", "birthdate", "dob", "dbirth", "dreg", "lastday"].includes(field)
        ? "date"
        : "text";
      control.value = control.type === "date" && isMasterlistEdit
        ? dateInputValue(rawRow[index], currentValue)
        : currentValue;
      control.required = isMasterlistEntry && field === "fullname";
      if (control.type === "text") control.maxLength = 5000;
    } else if (field === "status") {
      control = createSelectControl(
        getDashboardDropdownOptionValues(field, statusOptions),
        currentValue,
        "Select status",
        true,
        field,
      );
    } else if (field === "posting") {
      control = createSelectControl(
        getDashboardDropdownOptionValues(field, postingOptions),
        currentValue,
        "Select posting",
        true,
        field,
      );
    } else if (field === "lastday") {
      control = document.createElement("input");
      control.type = "date";
      control.value = dateInputValue(rawRow[index], currentValue);
    } else if (MANNING_DATE_FIELDS.has(field)) {
      control = document.createElement("input");
      control.type = "date";
      control.value = dateInputValue(rawRow[index], currentValue);
    } else if (field === "coorremarks") {
      control = document.createElement("textarea");
      control.rows = 3;
      control.maxLength = 5000;
      control.value = currentValue;
    } else if (field === "completeaddress") {
      control = document.createElement("textarea");
      control.rows = 3;
      control.maxLength = 5000;
      control.value = currentValue;
    } else if (field === "contactnumber") {
      control = document.createElement("input");
      control.type = "tel";
      control.maxLength = 50;
      control.value = currentValue;
    } else if (field === "areaassignmentsection") {
      control = createSelectControl(
        getDashboardDropdownOptionValues(
          field,
          options.areaAssignments || [],
        ),
        currentValue,
        "Select area assignment",
        false,
        field,
      );
    } else if (field === "position") {
      control = createSelectControl(
        getDashboardDropdownOptionValues(field, options.positions || []),
        currentValue,
        "Select position",
        false,
        field,
      );
    } else {
      control = document.createElement("input");
      control.type = "text";
      control.value = currentValue;
      control.readOnly = true;
    }
    if (isReadOnlyMasterlistField && control instanceof HTMLInputElement) {
      control.readOnly = true;
      control.setAttribute("aria-readonly", "true");
    }

    control.autocomplete = "off";
    control.name = `column-${index}`;
    if (
      (isMasterlistForm && !isReadOnlyMasterlistField) ||
      (!isMasterlistForm && manningAddFields.has(field))
    ) {
      control.dataset.field = field;
      control.dataset.originalValue = control.value;
    }
    const formattedDatePicker = control instanceof HTMLInputElement &&
        control.type === "date"
      ? attachFormattedDatePicker(control, header)
      : null;
    if (formattedDatePicker) {
      label.appendChild(formattedDatePicker);
    } else if (
      control instanceof HTMLSelectElement ||
      (control instanceof HTMLInputElement && control.list)
    ) {
      if (
        isMasterlistForm &&
        (
          MASTERLIST_RECORD_STATUS_FIELDS.has(field) ||
          (isMasterlistEdit && index === MASTERLIST_STATUS_COLUMN_INDEX)
        )
      ) {
        label.appendChild(control);
      } else {
        label.appendChild(addDropdownOptionEditor(
          control,
          dropdownOptionField,
          header,
        ));
      }
    } else {
      label.appendChild(control);
    }
    if (
      field === "empcode" &&
      !isEditing &&
      !isMasterlistForm &&
      !hasFullNameField
    ) {
      const fullNamePreview = document.createElement("span");
      fullNamePreview.className =
        "form-message employee-lookup-name hidden";
      fullNamePreview.dataset.employeeLookupName = "";
      label.appendChild(fullNamePreview);
    }
    els.rowFields.appendChild(label);
  });
}

function renderLeaveMonitoringFields(row, rawRow, isEditing) {
  const controls = new Map();
  const canEditApprovalFields = state.profile?.role === "master_admin";
  LEAVE_MONITORING_FIELDS.forEach((definition) => {
    const index = state.headers.findIndex((header) =>
      normalizeHeader(header) === normalizeHeader(definition.label)
    );
    if (index < 0) {
      throw new Error(
        `The LEAVE MONITORING tab is missing the "${definition.label}" column.`,
      );
    }

    const label = document.createElement("label");
    label.textContent = definition.label;
    const currentValue = isEditing
      ? String(row[index] ?? "")
      : !canEditApprovalFields && definition.field === "status"
      ? "PENDING"
      : "";
    let control;
    if (definition.type === "select") {
      control = document.createElement("select");
      const dropdownOptions = definition.field === "leavetype"
        ? getDashboardDropdownOptionValues("leavetype", LEAVE_TYPE_OPTIONS)
        : definition.field === "approvebyint"
        ? getDashboardDropdownOptionValues(
          "approvebyint",
          LEAVE_APPROVER_OPTIONS,
        )
        : LEAVE_MONITORING_STATUS_OPTIONS;
      control.add(new Option(`Select ${definition.label.toLowerCase()}`, ""));
      dropdownOptions.forEach((option) => control.add(new Option(option, option)));
      const matchingOption = dropdownOptions.find((option) =>
        option.toUpperCase() === currentValue.trim().toUpperCase()
      );
      if (currentValue && !matchingOption) {
        control.add(new Option(currentValue, currentValue));
      }
      control.value = matchingOption || currentValue;
    } else if (definition.type === "textarea") {
      control = document.createElement("textarea");
      control.rows = 3;
      control.maxLength = 5000;
      control.value = currentValue;
    } else {
      control = document.createElement("input");
      control.type = definition.type;
      control.value = definition.type === "date" && isEditing
        ? dateInputValue(rawRow[index], currentValue)
        : currentValue;
      if (definition.type === "text") {
        control.maxLength = 5000;
      }
    }
    control.name = `leave-${definition.field}`;
    control.dataset.field = definition.field;
    control.dataset.originalValue = currentValue;
    control.required = Boolean(definition.required) &&
      (
        canEditApprovalFields ||
        !LEAVE_MONITORING_ADMIN_FIELDS.has(definition.field)
      );
    control.autocomplete = "off";
    if (
      !canEditApprovalFields &&
      LEAVE_MONITORING_ADMIN_FIELDS.has(definition.field)
    ) {
      control.disabled = true;
      control.setAttribute("aria-disabled", "true");
    }
    if (definition.readOnly) {
      control.readOnly = true;
      control.setAttribute("aria-readonly", "true");
    }
    const datePicker = control instanceof HTMLInputElement &&
        control.type === "date"
      ? attachFormattedDatePicker(control, definition.label)
      : null;
    if (datePicker) {
      label.appendChild(datePicker);
    } else if (
      definition.field === "leavetype" ||
      (canEditApprovalFields && definition.field === "approvebyint")
    ) {
      label.appendChild(
        addDropdownOptionEditor(control, definition.field, definition.label),
      );
    } else {
      label.appendChild(control);
    }
    els.rowFields.appendChild(label);
    controls.set(definition.field, control);
  });

  const startControl = controls.get("leavestart");
  const endControl = controls.get("leaveend");
  const updateEndDateMinimum = () => {
    endControl.min = startControl.value;
  };
  startControl.addEventListener("change", updateEndDateMinimum);
  updateEndDateMinimum();

  const employeeCodeControl = controls.get("empcode");
  employeeCodeControl.addEventListener("change", () => {
    lookupLeaveMonitoringEmployee(employeeCodeControl, controls);
  });
}

async function lookupLeaveMonitoringEmployee(employeeCodeControl, controls) {
  const empCode = employeeCodeControl.value.trim().toUpperCase();
  const requestId = ++state.leaveEmployeeLookupRequest;
  const isCurrentRequest = () =>
    requestId === state.leaveEmployeeLookupRequest &&
    empCode === employeeCodeControl.value.trim().toUpperCase();
  const employeeFields = ["fullname"];
  if (!empCode) {
    employeeFields.forEach((field) => {
      controls.get(field).value = "";
    });
    els.rowMessage.textContent = "Enter an EMPCODE to load employee details.";
    els.rowMessage.classList.remove("error", "hidden");
    els.saveRowButton.disabled = true;
    return;
  }

  els.rowMessage.textContent = "Looking up employee...";
  els.rowMessage.classList.remove("error", "hidden");
  els.saveRowButton.disabled = true;
  try {
    const result = await api("leaveEmployeeLookup", {
      sheetName: state.sheetName,
      empCode,
    });
    if (!isCurrentRequest()) return;
    if (!result.found) {
      throw new Error(`Employee code "${empCode}" was not found in MASTERLIST TEMPLATE.`);
    }
    controls.get("fullname").value = result.employee.fullname;
    els.rowMessage.textContent = "Employee details loaded.";
    els.rowMessage.classList.remove("error");
    els.rowMessage.classList.remove("hidden");
    els.saveRowButton.disabled = false;
  } catch (error) {
    if (!isCurrentRequest()) return;
    employeeFields.forEach((field) => {
      controls.get(field).value = "";
    });
    els.rowMessage.textContent = error.message || "Could not look up this employee.";
    els.rowMessage.classList.add("error");
    els.rowMessage.classList.remove("hidden");
    els.saveRowButton.disabled = true;
  }
}

function renderPlantillaCrossTrainingFields(row, isEditing) {
  const fieldDefinitions = [
    {
      field: "empcode",
      label: "EMPCODE",
      aliases: ["EMPCODE", "EMPLOYEE CODE", "EMP CODE"],
    },
    {
      field: "status",
      label: "STATUS",
      aliases: ["STATUS"],
      options: getDashboardDropdownOptionValues(
        "status",
        ["ACTIVE", "INACTIVE", "AWOL"],
      ),
      placeholder: "Select status",
      normalizeChoice: true,
    },
    {
      field: "posting",
      label: "POSTING/NON-POSTING",
      aliases: ["POSTING/NON-POSTING", "POSTING"],
      options: getDashboardDropdownOptionValues(
        "posting",
        ["POSTING", "NON-POSTING"],
      ),
      placeholder: "Select posting",
      normalizeChoice: true,
    },
    {
      field: "areaassignmentsection",
      label: "AREA ASSIGNMENT/SECTION",
      aliases: ["AREA ASSIGNMENT/SECTION", "AREA ASSIGNMENT", "AREA", "SECTION"],
      options: getDashboardDropdownOptionValues(
        "areaassignmentsection",
        state.manningReferenceAreaOptions,
      ),
      placeholder: "Select area assignment",
    },
    {
      field: "position",
      label: "POSITION",
      aliases: ["POSITION"],
      options: getDashboardDropdownOptionValues(
        "position",
        state.manningReferencePositionOptions,
      ),
      placeholder: "Select position",
    },
  ];
  fieldDefinitions.forEach(({
    field,
    label,
    aliases,
    options,
    placeholder,
    normalizeChoice,
  }) => {
    const aliasSet = new Set(aliases.map(normalizeHeader));
    const matchingIndexes = state.headers.flatMap((header, index) =>
      aliasSet.has(normalizeHeader(header)) ? [index] : []
    );
    if (matchingIndexes.length !== 1) {
      throw new Error(
        `The ATTENDANCE CROSS TRAINING tab must contain exactly one ${label} column.`,
      );
    }
    const index = matchingIndexes[0];
    const value = String(row[index] ?? "");
    let control;
    if (field === "empcode") {
      control = document.createElement("input");
      control.type = "text";
      control.maxLength = 100;
      control.value = value;
      control.readOnly = isEditing;
      control.required = !isEditing;
    } else {
      control = createSelectControl(
        options,
        value,
        placeholder,
        Boolean(normalizeChoice),
        field,
      );
      control.required = true;
    }
    control.autocomplete = "off";
    control.name = `column-${index}`;
    control.dataset.field = field;
    control.dataset.originalValue = value;
    const labelElement = document.createElement("label");
    labelElement.textContent = state.headers[index] || label;
    labelElement.appendChild(field === "empcode"
      ? control
      : addDropdownOptionEditor(control, field, label));
    if (field === "empcode" && !isEditing) {
      const preview = document.createElement("span");
      preview.className = "form-message employee-lookup-name hidden";
      preview.dataset.employeeLookupName = "";
      labelElement.appendChild(preview);
    }
    els.rowFields.appendChild(labelElement);
  });

  const fullNameAliases = new Set(
    ["FULL NAME", "FULLNAME", "EMPLOYEE NAME", "NAME"].map(normalizeHeader),
  );
  const fullNameIndexes = state.headers.flatMap((header, index) =>
    fullNameAliases.has(normalizeHeader(header)) ? [index] : []
  );
  if (fullNameIndexes.length !== 1) {
    throw new Error(
      "The ATTENDANCE CROSS TRAINING tab must contain exactly one FULL NAME column.",
    );
  }
  const fullNameInput = document.createElement("input");
  fullNameInput.type = "hidden";
  fullNameInput.dataset.field = "fullname";
  fullNameInput.dataset.originalValue = String(row[fullNameIndexes[0]] ?? "");
  fullNameInput.value = fullNameInput.dataset.originalValue;
  els.rowFields.appendChild(fullNameInput);
}

function renderPlantillaAttendanceRelieverFields(row, isEditing, options) {
  const findColumn = (aliases, label, required = true) => {
    const aliasSet = new Set(aliases.map(normalizeHeader));
    const indexes = state.headers.flatMap((header, index) =>
      aliasSet.has(normalizeHeader(header)) ? [index] : []
    );
    if (indexes.length > 1 || (required && indexes.length !== 1)) {
      throw new Error(
        `The ATTENDANCE RELIEVER tab must contain ${required ? "exactly one" : "at most one"} ${label} column.`,
      );
    }
    return indexes[0] ?? -1;
  };
  const fieldDefinitions = [
    {
      field: "empcode",
      label: "EMPCODE",
      aliases: ["EMPCODE", "EMPLOYEE CODE", "EMP CODE"],
      type: "text",
    },
    {
      field: "areaassignmentsection",
      label: "AREA ASSIGNMENT/SECTION",
      aliases: ["AREA ASSIGNMENT/SECTION", "AREA ASSIGNMENT", "AREA", "SECTION"],
      options: getDashboardDropdownOptionValues(
        "areaassignmentsection",
        options.areaAssignments || state.manningReferenceAreaOptions,
      ),
      placeholder: "Select area assignment",
    },
    {
      field: "position",
      label: "POSITION",
      aliases: ["POSITION"],
      options: getDashboardDropdownOptionValues(
        "position",
        options.positions || state.manningReferencePositionOptions,
      ),
      placeholder: "Select position",
    },
  ];
  const statusIndex = findColumn(["STATUS"], "STATUS", false);
  if (statusIndex >= 0) {
    fieldDefinitions.splice(1, 0, {
      field: "status",
      label: "STATUS",
      aliases: ["STATUS"],
      options: getDashboardDropdownOptionValues(
        "status",
        ["ACTIVE", "INACTIVE", "AWOL"],
      ),
      placeholder: "Select status",
      normalizeChoice: true,
    });
  }
  const postingIndex = findColumn(
    ["POSTING/NON-POSTING", "POSTING"],
    "POSTING/NON-POSTING",
    false,
  );
  if (postingIndex >= 0) {
    fieldDefinitions.splice(statusIndex >= 0 ? 2 : 1, 0, {
      field: "posting",
      label: "POSTING/NON-POSTING",
      aliases: ["POSTING/NON-POSTING", "POSTING"],
      options: getDashboardDropdownOptionValues(
        "posting",
        ["POSTING", "NON-POSTING"],
      ),
      placeholder: "Select posting",
      normalizeChoice: true,
    });
  }

  fieldDefinitions.forEach(({
    field,
    label,
    aliases,
    options: fieldOptions,
    placeholder,
    normalizeChoice,
  }) => {
    const index = findColumn(aliases, label);
    const value = String(row[index] ?? "");
    let control;
    if (field === "empcode") {
      control = document.createElement("input");
      control.type = "text";
      control.maxLength = 100;
      control.value = value;
      control.readOnly = isEditing;
      control.required = !isEditing;
    } else {
      control = createSelectControl(
        fieldOptions,
        value,
        placeholder,
        Boolean(normalizeChoice),
        field,
      );
      control.required = true;
    }
    control.autocomplete = "off";
    control.name = `column-${index}`;
    control.dataset.field = field;
    control.dataset.originalValue = value;
    const labelElement = document.createElement("label");
    labelElement.textContent = state.headers[index] || label;
    labelElement.appendChild(field === "empcode"
      ? control
      : addDropdownOptionEditor(control, field, label));
    if (field === "empcode" && !isEditing) {
      const preview = document.createElement("span");
      preview.className = "form-message employee-lookup-name hidden";
      preview.dataset.employeeLookupName = "";
      labelElement.appendChild(preview);
    }
    els.rowFields.appendChild(labelElement);
  });

  if (!isEditing) {
    const fullNameIndex = findColumn(
      ["FULL NAME", "FULLNAME", "EMPLOYEE NAME", "NAME"],
      "FULL NAME",
    );
    const fullNameInput = document.createElement("input");
    fullNameInput.type = "hidden";
    fullNameInput.dataset.field = "fullname";
    fullNameInput.dataset.originalValue = "";
    fullNameInput.value = "";
    fullNameInput.name = `column-${fullNameIndex}`;
    els.rowFields.appendChild(fullNameInput);
  }
}

function duplicateEmployeeCodeExists(value) {
  const empCode = String(value ?? "").trim().toUpperCase();
  if (!empCode) return false;
  const empCodeIndex = state.headers.findIndex((header) => normalizeHeader(header) === "empcode");
  return empCodeIndex >= 0 && state.rows.some((row) =>
    String(row[empCodeIndex] ?? "").trim().toUpperCase() === empCode
  );
}

function showDuplicateEmployeeCodeNotice(control, value) {
  control.setAttribute("aria-invalid", "true");
  showNoticeModal(
    `EMPCODE "${value.trim()}" already exists. Data will not be saved.`,
    "Duplicate EMPCODE",
    () => clearDuplicateEmployeeCode(control),
  );
}

function clearDuplicateEmployeeCode(control) {
  control.value = "";
  control.removeAttribute("aria-invalid");
  control.focus();
}

function getDashboardDropdownOptionValues(field, defaults = []) {
  const normalizedField = normalizeHeader(field);
  const hidden = new Set(
    (state.dashboardHiddenDropdownOptions[normalizedField] || []).map((value) =>
      String(value).trim().toUpperCase()
    ),
  );
  const options = new Map();
  [...defaults, ...(state.dashboardDropdownOptions[normalizedField] || [])]
    .forEach((value) => {
      const option = String(value).trim();
      const key = option.toUpperCase();
      if (option && !hidden.has(key) && !options.has(key)) {
        options.set(key, option);
      }
    });
  return [...options.values()];
}

function getDropdownControlOptionValues(control) {
  const options = control instanceof HTMLInputElement && control.list
    ? control.list.options
    : control instanceof HTMLSelectElement
    ? control.options
    : [];
  return [...options]
    .map((option) => option.value.trim())
    .filter(Boolean);
}

function appendDropdownOption(control, value) {
  if (control instanceof HTMLSelectElement) {
    const alreadyExists = [...control.options].some((option) =>
      option.value.trim().toUpperCase() === value.toUpperCase()
    );
    if (alreadyExists) return;
    const option = document.createElement("option");
    option.value = value;
    option.textContent = value;
    option.dataset.sharedDropdownOption = "true";
    control.appendChild(option);
  } else if (control instanceof HTMLInputElement && control.list) {
    const datalist = control.list;
    const alreadyExists = [...datalist.options].some((option) =>
      option.value.trim().toUpperCase() === value.toUpperCase()
    );
    if (alreadyExists) return;
    const option = document.createElement("option");
    option.value = value;
    option.dataset.sharedDropdownOption = "true";
    datalist.appendChild(option);
  }
}

function addDropdownOptionEditor(control, field, label) {
  const normalizedField = normalizeHeader(field);
  control.dataset.dropdownField = normalizedField;
  for (const value of getDashboardDropdownOptionValues(normalizedField)) {
    appendDropdownOption(control, value);
  }

  const wrapper = document.createElement("span");
  wrapper.className = `dropdown-option-control dropdown-option-${normalizedField}`;
  if (control.parentNode) control.replaceWith(wrapper);
  wrapper.appendChild(control);

  const button = document.createElement("button");
  button.className = "dropdown-option-add";
  button.type = "button";
  button.title = `Manage options for ${label}`;
  button.setAttribute("aria-label", `Manage options for ${label}`);
  button.innerHTML = `<svg viewBox="0 0 24 24" aria-hidden="true"><path d="M12 5v14M5 12h14"/><path d="M20 3 21 4 13 12 10 13 11 10Z"/></svg>`;
  button.addEventListener("mousedown", (event) => event.preventDefault());
  button.addEventListener("click", (event) => {
    event.preventDefault();
    event.stopPropagation();
    openDropdownOptionsDialog(normalizedField, label, control);
  });
  wrapper.appendChild(button);
  return wrapper;
}

function openDropdownOptionsDialog(field, label, control) {
  if (!state.activeCategory || !state.spreadsheetId) {
    toast("Select a dashboard before managing dropdown options.");
    return;
  }
  state.dropdownOptionContext = {
    category: state.activeCategory,
    spreadsheetId: state.spreadsheetId,
    field,
    label,
    control,
  };
  els.dropdownOptionsTitle.textContent = `Manage ${label} options`;
  els.dropdownOptionsDescription.textContent =
    "Add or remove choices shared by users of this dashboard.";
  els.dropdownOptionsInput.value = "";
  els.dropdownOptionsMessage.textContent = "";
  els.dropdownOptionsMessage.classList.remove("error");
  renderDropdownOptionsList();
  if (!els.dropdownOptionsDialog.open) els.dropdownOptionsDialog.showModal();
  els.dropdownOptionsInput.focus();
}

function renderDropdownOptionsList() {
  const context = state.dropdownOptionContext;
  const options = context
    ? getDropdownControlOptionValues(context.control)
    : [];
  els.dropdownOptionsCount.textContent = String(options.length);
  els.dropdownOptionsList.replaceChildren();
  if (!options.length) {
    const empty = document.createElement("li");
    empty.className = "dropdown-options-empty";
    empty.textContent = "No choices are available. Add an option to get started.";
    els.dropdownOptionsList.appendChild(empty);
    return;
  }
  [...options].sort((first, second) => first.localeCompare(second)).forEach((value) => {
    const item = document.createElement("li");
    item.className = "dropdown-option-item";
    const text = document.createElement("span");
    text.textContent = value;
    const removeButton = document.createElement("button");
    removeButton.className = "dropdown-option-delete";
    removeButton.type = "button";
    removeButton.setAttribute("aria-label", `Delete ${value}`);
    removeButton.title = `Delete ${value}`;
    removeButton.innerHTML = `<svg viewBox="0 0 24 24" aria-hidden="true"><path d="M4 7h16M10 11v6M14 11v6"/><path d="m6 7 1 14h10l1-14M9 7V4h6v3"/></svg>`;
    removeButton.addEventListener("click", () =>
      deleteDropdownOption(value, removeButton)
    );
    item.append(text, removeButton);
    els.dropdownOptionsList.appendChild(item);
  });
}

async function saveDropdownOption(event) {
  event.preventDefault();
  const context = state.dropdownOptionContext;
  if (!context || state.savingDropdownOption) return;
  const value = els.dropdownOptionsInput.value.trim().replace(/\s+/g, " ")
    .toUpperCase();
  if (!value) {
    setDropdownOptionsMessage("Enter an option before adding it.", true);
    els.dropdownOptionsInput.focus();
    return;
  }
  if (value.length > 200) {
    setDropdownOptionsMessage("Options can be up to 200 characters.", true);
    els.dropdownOptionsInput.focus();
    return;
  }
  const savedOptions = state.dashboardDropdownOptions[context.field] || [];
  if (savedOptions.some((option) => option.toUpperCase() === value)) {
    setDropdownOptionsMessage(`"${value}" is already a saved custom option.`);
    return;
  }
  const controlOptions = context.control instanceof HTMLSelectElement
    ? [...context.control.options]
    : context.control instanceof HTMLInputElement && context.control.list
    ? [...context.control.list.options]
    : [];
  if (
    controlOptions.some((option) =>
      option.value.trim().toUpperCase() === value &&
      option.dataset.sharedDropdownOption !== "true"
    )
  ) {
    setDropdownOptionsMessage(`"${value}" is already available in this dropdown.`);
    return;
  }
  state.savingDropdownOption = true;
  setDropdownOptionsBusy(true);
  try {
    const result = await api("dropdownOptionAdd", {
      category: context.category,
      spreadsheetId: context.spreadsheetId,
      field: context.field,
      value,
    });
    const savedValue = String(result.value || value);
    if (isCurrentDropdownOptionContext(context)) {
      const currentOptions = state.dashboardDropdownOptions[context.field] || [];
      state.dashboardDropdownOptions[context.field] = [
        ...currentOptions.filter((option) =>
          option.toUpperCase() !== savedValue.toUpperCase()
        ),
        savedValue,
      ];
      state.dashboardHiddenDropdownOptions[context.field] =
        (state.dashboardHiddenDropdownOptions[context.field] || [])
          .filter((option) => option.toUpperCase() !== savedValue.toUpperCase());
      document.querySelectorAll("[data-dropdown-field]").forEach((control) => {
        if (normalizeHeader(control.dataset.dropdownField) === context.field) {
          appendDropdownOption(control, savedValue);
        }
      });
      renderDropdownOptionsList();
    }
    els.dropdownOptionsInput.value = "";
    setDropdownOptionsMessage(`Added "${savedValue}".`);
  } catch (error) {
    setDropdownOptionsMessage(
      error.message || `Could not add an option for ${context.label}.`,
      true,
    );
  } finally {
    state.savingDropdownOption = false;
    setDropdownOptionsBusy(false);
    applyPendingAppUpdate();
  }
}

async function deleteDropdownOption(value, button) {
  const context = state.dropdownOptionContext;
  if (!context || state.savingDropdownOption) return;
  let confirmed = false;
  try {
    confirmed = await confirmModal(
      `Delete "${value}" from this shared dropdown? Existing spreadsheet values will not be changed.`,
    );
  } catch (error) {
    setDropdownOptionsMessage(
      error.message || "Could not confirm deleting this option.",
      true,
    );
    return;
  }
  if (!confirmed) return;
  state.savingDropdownOption = true;
  button.disabled = true;
  setDropdownOptionsBusy(true);
  try {
    await api("dropdownOptionDelete", {
      category: context.category,
      spreadsheetId: context.spreadsheetId,
      field: context.field,
      value,
    });
    if (isCurrentDropdownOptionContext(context)) {
      state.dashboardDropdownOptions[context.field] =
        (state.dashboardDropdownOptions[context.field] || [])
          .filter((option) => option.toUpperCase() !== value.toUpperCase());
      const hiddenOptions = state.dashboardHiddenDropdownOptions[context.field] ||
        [];
      if (!hiddenOptions.some((option) =>
        option.toUpperCase() === value.toUpperCase()
      )) {
        state.dashboardHiddenDropdownOptions[context.field] = [
          ...hiddenOptions,
          value,
        ];
      }
      document.querySelectorAll("[data-dropdown-field]").forEach((control) => {
        if (normalizeHeader(control.dataset.dropdownField) !== context.field) return;
        removeDropdownOption(control, value);
      });
      renderDropdownOptionsList();
    }
    setDropdownOptionsMessage(`Deleted "${value}". Existing spreadsheet values were kept.`);
  } catch (error) {
    setDropdownOptionsMessage(
      error.message || `Could not delete "${value}".`,
      true,
    );
  } finally {
    state.savingDropdownOption = false;
    setDropdownOptionsBusy(false);
    applyPendingAppUpdate();
  }
}

function isCurrentDropdownOptionContext(context) {
  return state.activeCategory === context.category &&
    state.spreadsheetId === context.spreadsheetId &&
    state.dropdownOptionContext?.field === context.field;
}

function removeDropdownOption(control, value) {
  const options = control instanceof HTMLInputElement && control.list
    ? control.list.options
    : control instanceof HTMLSelectElement
    ? control.options
    : [];
  [...options].forEach((option) => {
    if (option.value.trim().toUpperCase() !== value.toUpperCase()) return;
    if (control instanceof HTMLSelectElement && control.value === option.value) {
      control.value = "";
    }
    option.remove();
  });
}

function setDropdownOptionsMessage(message, isError = false) {
  els.dropdownOptionsMessage.textContent = message;
  els.dropdownOptionsMessage.classList.toggle("error", isError);
}

function setDropdownOptionsBusy(isBusy) {
  els.addDropdownOptionButton.disabled = isBusy;
  els.dropdownOptionsInput.disabled = isBusy;
  els.closeDropdownOptionsButton.disabled = isBusy;
  els.doneDropdownOptionsButton.disabled = isBusy;
  els.dropdownOptionsList.querySelectorAll("button").forEach((button) => {
    button.disabled = isBusy;
  });
}

function closeDropdownOptionsDialog() {
  if (state.savingDropdownOption) return;
  if (els.dropdownOptionsDialog.open) els.dropdownOptionsDialog.close();
}

function syncDashboardDropdownControls() {
  document.querySelectorAll("[data-dropdown-field]").forEach((control) => {
    const field = normalizeHeader(control.dataset.dropdownField);
    const options = control instanceof HTMLInputElement && control.list
      ? control.list.options
      : control instanceof HTMLSelectElement
      ? control.options
      : [];
    [...options].forEach((option) => {
      if (option.dataset.sharedDropdownOption === "true") option.remove();
      if (
        (state.dashboardHiddenDropdownOptions[field] || []).some((hidden) =>
          hidden.toUpperCase() === option.value.trim().toUpperCase()
        )
      ) {
        if (
          control instanceof HTMLSelectElement &&
          control.value === option.value
        ) {
          control.value = "";
        }
        option.remove();
      }
    });
    for (const value of getDashboardDropdownOptionValues(field)) {
      appendDropdownOption(control, value);
    }
  });
}

function createSelectControl(
  values,
  currentValue,
  placeholder,
  normalizeChoice = false,
  field = "",
) {
  const select = document.createElement("select");
  const placeholderOption = document.createElement("option");
  placeholderOption.value = "";
  placeholderOption.textContent = placeholder;
  select.appendChild(placeholderOption);
  const normalizedCurrentValue = normalizeChoice ? currentValue.trim().toUpperCase() : currentValue;
  const options = values.map((value) => normalizeChoice ? value.toUpperCase() : value);
  const hiddenOptions = new Set(
    (state.dashboardHiddenDropdownOptions[normalizeHeader(field)] || []).map(
      (value) => value.toUpperCase(),
    ),
  );
  if (
    normalizedCurrentValue &&
    !options.includes(normalizedCurrentValue) &&
    !hiddenOptions.has(normalizedCurrentValue.toUpperCase())
  ) {
    options.push(normalizedCurrentValue);
  }
  [...new Set(options)].forEach((value) => {
    const option = document.createElement("option");
    option.value = value;
    option.textContent = value;
    select.appendChild(option);
  });
  select.value = normalizedCurrentValue;
  return select;
}

function dateInputValue(rawValue, formattedValue) {
  if (typeof rawValue === "number" && Number.isFinite(rawValue)) {
    const timestamp = Date.UTC(1899, 11, 30) + Math.floor(rawValue) * 86_400_000;
    return new Date(timestamp).toISOString().slice(0, 10);
  }
  const value = String(rawValue ?? formattedValue ?? "").trim();
  if (/^\d{4}-\d{2}-\d{2}$/.test(value)) return value;
  const parsed = parseDashboardDate(value);
  if (!parsed) return "";
  const pad = (part) => String(part).padStart(2, "0");
  return `${parsed.getUTCFullYear()}-${pad(parsed.getUTCMonth() + 1)}-${pad(parsed.getUTCDate())}`;
}

function attachFormattedDatePicker(input, label = "Date") {
  if (input.parentElement?.classList.contains("date-picker-control")) {
    return input.parentElement;
  }
  const wrapper = document.createElement("span");
  wrapper.className = "date-picker-control";

  const display = document.createElement("input");
  display.type = "text";
  display.className = "date-picker-display";
  display.readOnly = true;
  display.autocomplete = "off";
  display.placeholder = "Select date";
  display.setAttribute("aria-label", `${label} date`);

  const clearButton = document.createElement("button");
  clearButton.className = "date-picker-clear";
  clearButton.type = "button";
  clearButton.setAttribute("aria-label", `Clear ${label.toLowerCase()}`);
  clearButton.title = `Clear ${label.toLowerCase()}`;
  clearButton.textContent = "×";

  const button = document.createElement("button");
  button.className = "date-picker-trigger";
  button.type = "button";
  button.setAttribute("aria-label", `Choose ${label.toLowerCase()}`);
  button.title = `Choose ${label.toLowerCase()}`;
  button.innerHTML = `<svg viewBox="0 0 24 24" aria-hidden="true"><rect x="3.5" y="5" width="17" height="16" rx="2"/><path d="M7.5 3v4M16.5 3v4M4 9.5h16M8 13h.01M12 13h.01M16 13h.01M8 17h.01M12 17h.01"/></svg>`;

  input.classList.add("date-picker-native");
  input.tabIndex = -1;
  input.setAttribute("aria-hidden", "true");
  input.required = false;
  const openPicker = () => {
    if (input.disabled) return;
    if (typeof input.showPicker === "function") {
      input.showPicker();
    } else {
      input.focus();
      input.click();
    }
  };
  const updateDisplay = () => {
    const formattedValue = formatDatePickerValue(input.value);
    display.value = formattedValue;
    clearButton.hidden = !input.value;
    display.setAttribute(
      "aria-label",
      formattedValue ? `${label}: ${formattedValue}` : `${label} date`,
    );
  };
  display.addEventListener("click", openPicker);
  button.addEventListener("click", openPicker);
  display.addEventListener("keydown", (event) => {
    if (event.key !== "Enter" && event.key !== " ") return;
    event.preventDefault();
    openPicker();
  });
  clearButton.addEventListener("click", () => {
    if (input.disabled) return;
    input.value = "";
    input.dispatchEvent(new Event("input", { bubbles: true }));
    input.dispatchEvent(new Event("change", { bubbles: true }));
  });
  input.addEventListener("input", updateDisplay);
  input.addEventListener("change", updateDisplay);

  const parent = input.parentNode;
  if (parent) parent.replaceChild(wrapper, input);
  wrapper.append(display, input, clearButton, button);
  updateDisplay();
  return wrapper;
}

function formatDatePickerValue(value) {
  const date = parseDashboardDate(value);
  return date ? formatDashboardDate(date) : "";
}

function syncFormattedDatePicker(input) {
  const wrapper = input.parentElement;
  if (!wrapper?.classList.contains("date-picker-control")) return;
  const display = wrapper.querySelector(".date-picker-display");
  if (display) display.value = formatDatePickerValue(input.value);
}

function momDateInputValue(value, rawValue) {
  const date = parseDashboardDate(value, rawValue);
  if (!date) return "";
  const pad = (part) => String(part).padStart(2, "0");
  return `${date.getUTCFullYear()}-${pad(date.getUTCMonth() + 1)}-${pad(date.getUTCDate())}`;
}

function formatDashboardCell(value, rawValue, header) {
  const text = String(value ?? "");
  const normalizedHeader = normalizeHeader(header);
  if (
    !text.trim() ||
    !(
      normalizedHeader.includes("date") ||
      ["birthday", "birthdate", "dob", "lastday"].includes(normalizedHeader)
    )
  ) {
    return text;
  }

  const date = parseDashboardDate(value, rawValue);
  if (!date) return text;
  return formatDashboardDate(date);
}

function formatDashboardDateLabel(value, rawValue) {
  const date = parseDashboardDate(value, rawValue);
  return date ? formatDashboardDate(date) : String(value ?? "");
}

function parseAttendanceDateHeader(value, rawValue) {
  return parseDashboardDate(value) || parseDashboardDate(rawValue, rawValue);
}

function formatAttendanceDateHeader(value, rawValue) {
  const date = parseAttendanceDateHeader(value, rawValue);
  return date
    ? formatDashboardDate(date)
    : String(value ?? rawValue ?? "");
}

function formatDashboardDate(date) {
  const month = DASHBOARD_MONTH_FORMATTER.format(date).toUpperCase();
  return `${month} ${date.getUTCDate()}, ${date.getUTCFullYear()}`;
}

function parseDashboardDate(value, rawValue) {
  if (typeof rawValue === "number" && Number.isFinite(rawValue)) {
    return new Date(Date.UTC(1899, 11, 30) + Math.floor(rawValue) * 86_400_000);
  }

  const text = String(value ?? rawValue ?? "").trim();
  if (/^\d+(?:\.\d+)?$/.test(text)) {
    const serial = Number(text);
    if (Number.isFinite(serial) && serial >= 0 && serial < 100_000) {
      return new Date(Date.UTC(1899, 11, 30) + Math.floor(serial) * 86_400_000);
    }
  }
  let match = /^(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})(?:$|[T\s].*)/.exec(text);
  if (match) return createUtcDate(Number(match[1]), Number(match[2]), Number(match[3]));

  match = /^([a-z]+)[\s,./-]+(\d{1,2}),?[\s,./-]+(\d{4})(?:$|\s.*)/i.exec(text);
  if (!match) {
    match = /^(\d{1,2})[\s,./-]+([a-z]+),?[\s,./-]+(\d{4})(?:$|\s.*)/i.exec(text);
  }
  if (match) {
    const monthFirst = /^[a-z]/i.test(match[1]);
    const monthName = (monthFirst ? match[1] : match[2]).toLowerCase();
    const month = DASHBOARD_MONTH_NAMES.findIndex((name) =>
      monthName.length >= 3 && name.startsWith(monthName)
    ) + 1;
    const day = Number(monthFirst ? match[2] : match[1]);
    const year = Number(match[3]);
    if (month) return createUtcDate(year, month, day);
  }

  match = /^(\d{1,2})[/. -](\d{1,2})[/. -](\d{4})(?:$|\s.*)/.exec(text);
  if (match) {
    const first = Number(match[1]);
    const second = Number(match[2]);
    const month = first > 12 ? second : first;
    const day = first > 12 ? first : second;
    return createUtcDate(Number(match[3]), month, day);
  }

  return null;
}

function getSilAnniversaryDate(hireDate, year) {
  const month = hireDate.getUTCMonth() + 1;
  const lastDay = new Date(Date.UTC(year, month, 0)).getUTCDate();
  return createUtcDate(year, month, Math.min(hireDate.getUTCDate(), lastDay));
}

function createUtcDate(year, month, day) {
  const date = new Date(Date.UTC(year, month - 1, day));
  if (
    date.getUTCFullYear() !== year ||
    date.getUTCMonth() !== month - 1 ||
    date.getUTCDate() !== day
  ) {
    return null;
  }
  return date;
}

function isLeaveEntryLoaded(rowNumber, empCode) {
  const empCodeIndex = state.headers.findIndex((header) =>
    normalizeHeader(header) === "empcode"
  );
  const rowIndex = state.rowNumbers.indexOf(rowNumber);
  return empCodeIndex >= 0 &&
    rowIndex >= 0 &&
    String(state.rows[rowIndex]?.[empCodeIndex] ?? "").trim().toUpperCase() ===
      empCode.trim().toUpperCase();
}

async function saveRow(event) {
  event.preventDefault();
  const isMasterlist = isMasterlistTemplateSheet();
  const isIdrEntry = isIdrSheet() && state.editingEmpCode === null;
  const isLeaveMonitoring = isLeaveMonitoringSheet();
  const isPlantillaCrossTraining = isManningCrossTrainingSheet();
  const isPlantillaAttendanceReliever = isManningAttendanceRelieverSheet();
  const isMasterlistEntry = isMasterlist && state.editingEmpCode === null;
  const isMasterlistInactiveEdit = isMasterlist &&
    state.masterlistEditMode === "inactive";
  const isMasterlistEdit = isMasterlist &&
    state.editingEmpCode !== null &&
    !isMasterlistInactiveEdit;
  if (
    !canEditManningRows() &&
    !isIdrEntry &&
    !isMasterlistEntry &&
    !isMasterlistEdit &&
    !isMasterlistInactiveEdit &&
    !isLeaveMonitoring
  ) {
    toast("Adding entries is only available on the MANNING, ATTENDANCE CROSS TRAINING, ATTENDANCE RELIEVER, MASTERLIST TEMPLATE, or IDR sheet.");
    return;
  }
  if (state.savingRow) return;

  const controls = Array.from(els.rowFields.querySelectorAll("[data-field]"));
  const isEditing = state.editingEmpCode !== null;
  const empCodeControl = controls.find((control) => control.dataset.field === "empcode");
  if (!isEditing && !isIdrEntry && !empCodeControl?.value.trim()) {
    els.rowMessage.textContent = "Enter an EMPCODE before saving.";
    els.rowMessage.classList.add("error");
    return;
  }
  if (
    !isEditing &&
    isManningSheet() &&
    !controls.find((control) => control.dataset.field === "fullname")?.value.trim()
  ) {
    els.rowMessage.textContent =
      "Enter a valid EMPCODE to look up FULL NAME from MIKA before saving.";
    els.rowMessage.classList.add("error");
    els.rowMessage.classList.remove("hidden");
    return;
  }
  if (isIdrEntry) {
    const missingFields = IDR_ENTRY_FIELDS
      .filter(({ field }) =>
        !controls.find((control) => control.dataset.field === field)?.value.trim()
      )
      .map(({ label }) => label);
    if (missingFields.length) {
      els.rowMessage.textContent =
        `Complete all fields before adding the entry: ${missingFields.join(", ")}.`;
      els.rowMessage.classList.add("error");
      els.rowMessage.classList.remove("hidden");
      return;
    }
  }
  if (
    !isLeaveMonitoring &&
    !isEditing &&
    !isIdrEntry &&
    duplicateEmployeeCodeExists(empCodeControl.value)
  ) {
    showDuplicateEmployeeCodeNotice(empCodeControl, empCodeControl.value);
    return;
  }
  if (isLeaveMonitoring) {
    const missingFields = LEAVE_MONITORING_FIELDS
      .filter(({ field }) =>
        controls.find((control) => control.dataset.field === field)?.required &&
        !controls.find((control) => control.dataset.field === field)?.value.trim()
      )
      .map(({ label }) => label);
    if (missingFields.length) {
      els.rowMessage.textContent =
        `Complete these required fields: ${missingFields.join(", ")}.`;
      els.rowMessage.classList.add("error");
      els.rowMessage.classList.remove("hidden");
      return;
    }
    const leaveStart = parseDashboardDate(
      controls.find((control) => control.dataset.field === "leavestart")?.value,
    );
    const leaveEnd = parseDashboardDate(
      controls.find((control) => control.dataset.field === "leaveend")?.value,
    );
    if (!leaveStart || !leaveEnd || leaveEnd < leaveStart) {
      els.rowMessage.textContent =
        "Enter valid leave dates, with LEAVE END on or after LEAVE START.";
      els.rowMessage.classList.add("error");
      els.rowMessage.classList.remove("hidden");
      return;
    }
  }
  if (
    isPlantillaCrossTraining &&
    !isEditing &&
    [
      "fullname",
      "status",
      "posting",
      "areaassignmentsection",
      "position",
    ].some((field) =>
      !controls.find((control) => control.dataset.field === field)?.value.trim()
    )
  ) {
    els.rowMessage.textContent =
      "Enter an EMPCODE, confirm its FULL NAME from MIKA, and select STATUS, POSTING, AREA, and POSITION before adding the row.";
    els.rowMessage.classList.add("error");
    els.rowMessage.classList.remove("hidden");
    return;
  }
  if (
    isPlantillaAttendanceReliever &&
    !isEditing &&
    [
      "fullname",
      "areaassignmentsection",
      "position",
      ...controls
        .map((control) => control.dataset.field)
        .filter((field) => ["status", "posting"].includes(field)),
    ].some((field) =>
      !controls.find((control) => control.dataset.field === field)?.value.trim()
    )
  ) {
    els.rowMessage.textContent =
      "Enter an EMPCODE, confirm its FULL NAME from MIKA, and select the available employee fields before adding the row.";
    els.rowMessage.classList.add("error");
    els.rowMessage.classList.remove("hidden");
    return;
  }
  const changes = controls
    .filter((control) =>
      !isLeaveMonitoring ||
      state.profile?.role === "master_admin" ||
      !LEAVE_MONITORING_ADMIN_FIELDS.has(control.dataset.field)
    )
    .filter((control) => !isEditing || control.value !== control.dataset.originalValue)
    .filter((control) => !isMasterlistEntry || control.value.trim())
    .map((control) => ({
      field: control.dataset.field,
      value: control.type === "date"
        ? control.value
        : isLeaveMonitoring &&
            ["leavetype", "approvebyint"].includes(control.dataset.field)
        ? control.value
        : control.value.toUpperCase(),
    }));
  state.savingRow = true;
  els.saveRowButton.disabled = true;
  els.saveRowButton.textContent = "Saving...";
  els.rowMessage.textContent = "";
  els.rowMessage.classList.remove("error");
  try {
    const action = isLeaveMonitoring
      ? isEditing
        ? "leaveRowUpdate"
        : "leaveRowAppend"
      : isIdrEntry
      ? "idrRowAppend"
      : isPlantillaCrossTraining
      ? isEditing
        ? "plantillaRowUpdate"
        : "plantillaRowAppend"
      : isPlantillaAttendanceReliever
      ? isEditing
        ? "attendanceRelieverRowUpdate"
        : "attendanceRelieverRowAppend"
      : isMasterlistEntry
      ? "masterlistRowAppend"
      : isMasterlistInactiveEdit
      ? "masterlistInactiveRowUpdate"
      : isMasterlistEdit
      ? "masterlistRowUpdate"
      : isEditing
      ? "update"
      : "append";
    const result = await api(action, {
      sheetName: state.sheetName,
      recordSnapshot: isLeaveMonitoring && isEditing
        ? state.editingRowSnapshot
        : undefined,
      rowNumber: isLeaveMonitoring && isEditing
        ? state.editingRowNumber
        : undefined,
      empCode: isEditing
        ? state.editingEmpCode
        : empCodeControl?.value.trim(),
      changes
    }, {
      onQueued: () => {
        els.saveRowButton.textContent = "Queued...";
        els.rowMessage.textContent =
          "Queued - not saved yet. Waiting for spreadsheet confirmation.";
        els.rowMessage.classList.remove("hidden");
      },
      onStatus: (status) => {
        if (
          typeof status.error === "string" &&
          /(quota|rate.?limit|too many requests)/i.test(status.error)
        ) {
          els.rowMessage.textContent =
            "Google Sheets is rate-limited. This edit is still queued and is not saved until confirmed.";
          els.rowMessage.classList.remove("hidden", "error");
        }
      },
    });
    if (isEditing && result?.unchanged) {
      if (result.transferRequirements?.length) {
        showNoticeModal(
          `No changes were made. To transfer this row, complete: ${result.transferRequirements.join(", ")}.`,
          "Not transferred",
        );
        return;
      }
      els.rowDialog.close();
      toast("No changes to save.");
      return;
    }
    els.saveRowButton.textContent = "Saved...";
    els.rowMessage.textContent =
      "The spreadsheet confirmed the save. Refreshing this dashboard...";
    let refreshed = await loadSheetData();
    if (
      isLeaveMonitoring &&
      !isEditing &&
      Number.isInteger(result?.rowNumber)
    ) {
      for (
        let attempt = 0;
        refreshed && attempt < 3 &&
        !isLeaveEntryLoaded(result.rowNumber, empCodeControl.value);
        attempt += 1
      ) {
        await new Promise((resolve) => window.setTimeout(resolve, 500));
        refreshed = await loadSheetData();
      }
      refreshed = refreshed &&
        isLeaveEntryLoaded(result.rowNumber, empCodeControl.value);
    }
    if (isLeaveMonitoring && state.profile?.role === "master_admin") {
      void refreshLeaveApprovalNotifications();
    }
    els.rowDialog.close();
    if (isMasterlistInactiveEdit) {
      toast(refreshed
        ? "Inactive details updated."
        : "Inactive details saved, but the table could not be refreshed.");
    } else if (isMasterlistEdit) {
      toast(refreshed
        ? "Masterlist entry updated."
        : "Masterlist entry saved, but the table could not be refreshed.");
    } else if (isEditing && result?.transferred) {
      const destinationRow = Number.isInteger(result.destinationRow)
        ? ` (row ${result.destinationRow})`
        : "";
      toast(refreshed
        ? `Employee transferred to the INACTIVE sheet${destinationRow}.`
        : `Employee transferred to the INACTIVE sheet${destinationRow}, but the Manning table could not be refreshed.`);
    } else if (isEditing && result?.transferRequirements?.length) {
      showNoticeModal(
        `Row updated, but not transferred. Complete: ${result.transferRequirements.join(", ")}.`,
        "Not transferred",
      );
    } else if (isLeaveMonitoring) {
      const saveMessage = isEditing
        ? "Leave entry updated."
        : result?.notificationSent
        ? "Leave request submitted. Master administrators have been notified."
        : "Leave entry added.";
      const refreshWarning = refreshed
        ? ""
        : " The table could not be refreshed.";
      const notificationWarning = result?.notificationWarning
        ? ` ${result.notificationWarning}`
        : "";
      toast(`${saveMessage}${refreshWarning}${notificationWarning}`);
    } else if (isIdrEntry) {
      toast(refreshed
        ? "IDR entry added."
        : "IDR entry saved, but the table could not be refreshed.");
    } else if (!isMasterlistEdit) {
      toast(refreshed
        ? (isEditing
          ? "Row updated"
          : isMasterlistEntry
          ? "Masterlist entry added"
          : "Row added")
        : "Row saved, but the table could not be refreshed.");
    }
  } catch (error) {
    if (!isEditing && error.message === "That EMPCODE is already in use.") {
      showDuplicateEmployeeCodeNotice(empCodeControl, empCodeControl.value);
      return;
    }
    const message = error.message || "Could not save this row.";
    els.rowMessage.textContent = message;
    els.rowMessage.classList.add("error");
    showNoticeModal(message, "Save failed");
  } finally {
    state.savingRow = false;
    els.saveRowButton.disabled = false;
    els.saveRowButton.textContent = state.editingEmpCode !== null
      ? "Save changes"
      : isLeaveMonitoringSheet()
      ? "ADD LEAVE ENTRY"
      : isMasterlistTemplateSheet() || isIdrSheet()
      ? "Add entry"
      : "Add employee";
    applyPendingAppUpdate();
  }
}

async function deleteRow(rowIndex) {
  const isPlantillaCrossTraining = isManningCrossTrainingSheet();
  const isPlantillaAttendanceReliever = isManningAttendanceRelieverSheet();
  const isLeaveMonitoring = isLeaveMonitoringSheet();
  if (!canEditManningRows()) {
    toast("Deleting is only available on supported editable dashboards.");
    return;
  }
  if (state.savingRow || state.deletingRow) return;
  const empCodeIndex = state.headers.findIndex((header) => normalizeHeader(header) === "empcode");
  const empCode = String(state.rows[rowIndex]?.[empCodeIndex] ?? "").trim();
  const recordSnapshot = isLeaveMonitoring && state.rows[rowIndex]
    ? state.rows[rowIndex].map((value) => String(value ?? ""))
    : undefined;
  if (empCodeIndex < 0 || !empCode) {
    toast("This employee has no EMPCODE. Refresh the table and try again.");
    return;
  }
  const confirmationMessage = isPlantillaAttendanceReliever ||
      isPlantillaCrossTraining
    ? `Delete the ${isPlantillaAttendanceReliever ? "Attendance Reliever" : "Attendance Cross Training"} data for EMPCODE ${empCode}, starting from column B?`
    : isLeaveMonitoring
    ? `Delete this leave entry for EMPCODE ${empCode}?`
    : `Permanently delete the employee with EMPCODE ${empCode}?`;
  const confirmed = await confirmModal(confirmationMessage);
  if (!confirmed) {
    applyPendingAppUpdate();
    return;
  }
  state.deletingRow = true;
  try {
    const result = await api(
      isPlantillaCrossTraining
        ? "plantillaRowDelete"
        : isPlantillaAttendanceReliever
        ? "attendanceRelieverRowDelete"
        : isLeaveMonitoring
        ? "leaveRowDelete"
        : "delete",
      {
        sheetName: state.sheetName,
        empCode,
        recordSnapshot,
        rowNumber: isLeaveMonitoring ? state.rowNumbers[rowIndex] : undefined,
      },
    );
    if (isLeaveMonitoring && state.profile?.role === "master_admin") {
      void refreshLeaveApprovalNotifications();
    }
    const refreshed = await loadSheetData();
    const deleteMessage = refreshed
      ? isLeaveMonitoring
        ? "Leave entry deleted."
        : "Row deleted"
      : isLeaveMonitoring
      ? "Leave entry deleted, but the table could not be refreshed."
      : "Row deleted, but the table could not be refreshed.";
    toast(`${deleteMessage}${result?.notificationWarning ? ` ${result.notificationWarning}` : ""}`);
  } catch (error) {
    toast(error.message || "Could not delete this row.");
  } finally {
    state.deletingRow = false;
    applyPendingAppUpdate();
  }
}

async function deleteSelectedLeaveRows() {
  if (!isLeaveMonitoringSheet() || !canEditManningRows()) return;
  if (state.savingRow || state.deletingRow || !state.selectedLeaveRows.size) {
    return;
  }
  const entries = Array.from(state.selectedLeaveRows.values());
  const confirmed = await confirmModal(
    `Permanently delete ${entries.length} selected leave ${
      entries.length === 1 ? "entry" : "entries"
    }?`,
  );
  if (!confirmed) return;

  state.deletingRow = true;
  updateCrudControls();
  let deletedCount = 0;
  try {
    let result;
    try {
      result = await api("leaveRowsDelete", {
        sheetName: state.sheetName,
        entries: entries.map(({ empCode, recordSnapshot }) => ({
          empCode,
          recordSnapshot,
        })),
      });
      deletedCount = Number(result?.deletedCount) || entries.length;
    } catch (error) {
      if (error.message !== "Unsupported spreadsheet action.") throw error;
      const notificationWarnings = [];
      const orderedEntries = [...entries].sort((a, b) =>
        b.rowNumber - a.rowNumber
      );
      try {
        for (const entry of orderedEntries) {
          const deleteResult = await api("leaveRowDelete", {
            sheetName: state.sheetName,
            empCode: entry.empCode,
            recordSnapshot: entry.recordSnapshot,
            rowNumber: entry.rowNumber,
          });
          deletedCount += 1;
          if (deleteResult?.notificationWarning) {
            notificationWarnings.push(deleteResult.notificationWarning);
          }
        }
      } catch (fallbackError) {
        if (!deletedCount) throw fallbackError;
        state.selectedLeaveRows.clear();
        if (state.profile?.role === "master_admin") {
          void refreshLeaveApprovalNotifications();
        }
        await loadSheetData();
        toast(
          `${deletedCount} leave ${
            deletedCount === 1 ? "entry was" : "entries were"
          } deleted before another delete failed: ${
            fallbackError.message || "Unknown error."
          }`,
        );
        return;
      }
      result = {
        deletedCount,
        ...(notificationWarnings.length
          ? { notificationWarning: notificationWarnings.join(" ") }
          : {}),
      };
    }
    state.selectedLeaveRows.clear();
    if (state.profile?.role === "master_admin") {
      void refreshLeaveApprovalNotifications();
    }
    const refreshed = await loadSheetData();
    deletedCount = Number(result?.deletedCount) || deletedCount;
    const message = refreshed
      ? `${deletedCount} leave ${
        deletedCount === 1 ? "entry" : "entries"
      } deleted.`
      : `${deletedCount} leave ${
        deletedCount === 1 ? "entry" : "entries"
      } deleted, but the table could not be refreshed.`;
    toast(`${message}${result?.notificationWarning ? ` ${result.notificationWarning}` : ""}`);
  } catch (error) {
    toast(error.message || "Could not delete the selected leave entries.");
  } finally {
    state.deletingRow = false;
    updateCrudControls();
    applyPendingAppUpdate();
  }
}

function openQualifyManualSummary() {
  const manualRecords = state.qualifyManualRecords.slice(2).map((row) => {
    const incidentDate = parseDashboardDate(row[4], row[4]);
    const availmentDate = parseDashboardDate(row[7], row[7]);
    return {
      empCode: String(row[0] ?? "").trim(),
      fullName: String(row[1] ?? "").trim(),
      mikaStatus: String(row[2] ?? "").trim(),
      violation: String(row[3] ?? "").trim(),
      incidentDate,
      offenseNumber: Number(row[5]) || 1,
      leftDays: String(row[6] ?? "").trim(),
      availmentDate,
      eligibility: String(row[8] ?? "").trim().toUpperCase(),
    };
  }).filter((record) => record.empCode);
  state.qualifyRecords = manualRecords;
  openQualifySummaryReport();
}

function openQualifySummaryReport() {
  els.qualifySummaryButton.disabled = false;
  els.qualifySummaryButton.setAttribute("aria-disabled", "false");
  try {
    if (!els.qualifySummaryDialog.open) {
      els.qualifySummaryDialog.showModal();
    }
  } catch (error) {
    console.error("Could not open the QUALIFY summary dialog:", error);
  }
  try {
    renderQualifySummary();
  } catch (error) {
    console.error("Could not render the QUALIFY summary:", error);
    toast(error.message || "Could not render the QUALIFY summary.");
  }
}

function renderQualifySummary() {
  const records = state.qualifyRecords;
  const eligibleCount = records.filter(({ eligibility }) =>
    eligibility === "ELIGIBLE"
  ).length;
  const notEligibleCount = records.filter(({ eligibility }) =>
    eligibility === "NOT ELIGIBLE"
  ).length;
  const expiredCount = records.filter(({ leftDays }) =>
    leftDays === "EXPIRED"
  ).length;
  els.qualifySummaryTotal.textContent = String(records.length);
  els.qualifySummaryEligible.textContent = String(eligibleCount);
  els.qualifySummaryNotEligible.textContent = String(notEligibleCount);
  els.qualifySummaryExpired.textContent = String(expiredCount);
  els.qualifySummaryActiveStatus.textContent = String(
    records.filter(({ mikaStatus }) =>
      String(mikaStatus ?? "").trim().toUpperCase() === "ACTIVE"
    ).length,
  );
  const chartColors = new Map([
    ["ELIGIBLE", "#15803d"],
    ["NOT ELIGIBLE", "#b42318"],
    ["EXPIRED", "#7c3aed"],
  ]);
  if (els.qualifySummaryChart && els.qualifySummaryChartLegend) {
    render3dPieChart(
      els.qualifySummaryChart,
      els.qualifySummaryChartLegend,
      [
        { label: "ELIGIBLE", value: eligibleCount },
        { label: "NOT ELIGIBLE", value: notEligibleCount },
        { label: "EXPIRED", value: expiredCount },
      ],
      chartColors,
      "NO QUALIFICATION DATA",
      `Three-dimensional qualification eligibility chart, total ${records.length}`,
    );
  }

  const violationCounts = new Map();
  const offenseCounts = new Map();
  records.forEach((record) => {
    const violation = record.violation || "NO VIOLATION";
    if (!violationCounts.has(violation)) {
      violationCounts.set(violation, {
        total: 0,
        eligible: 0,
        notEligible: 0,
      });
    }
    const count = violationCounts.get(violation);
    count.total += 1;
    if (record.eligibility === "ELIGIBLE") count.eligible += 1;
    if (record.eligibility === "NOT ELIGIBLE") count.notEligible += 1;

    const offense = Number(record.offenseNumber) || 1;
    const offenseLabel = offense === 1
      ? "1st Offense"
      : offense === 2
      ? "2nd Offense"
      : `${offense}th Offense`;
    if (!offenseCounts.has(offenseLabel)) {
      offenseCounts.set(offenseLabel, {
        total: 0,
        eligible: 0,
        notEligible: 0,
      });
    }
    const offenseCount = offenseCounts.get(offenseLabel);
    offenseCount.total += 1;
    if (record.eligibility === "ELIGIBLE") offenseCount.eligible += 1;
    if (record.eligibility === "NOT ELIGIBLE") offenseCount.notEligible += 1;
  });

  const violationFragment = document.createDocumentFragment();
  [...violationCounts.entries()]
    .sort(([a], [b]) => a.localeCompare(b))
    .forEach(([violation, count]) => {
      const row = document.createElement("tr");
      [
        violation,
        String(count.total),
        String(count.eligible),
        String(count.notEligible),
      ].forEach((value) => {
        const cell = document.createElement("td");
        cell.textContent = value;
        row.appendChild(cell);
      });
      violationFragment.appendChild(row);
    });
  if (els.qualifySummaryViolationBody) {
    els.qualifySummaryViolationBody.replaceChildren(violationFragment);
  }
  if (!violationCounts.size && els.qualifySummaryViolationBody) {
    const row = document.createElement("tr");
    const cell = document.createElement("td");
    cell.colSpan = 4;
    cell.className = "qualify-empty";
    cell.textContent = "No records.";
    row.appendChild(cell);
    els.qualifySummaryViolationBody.replaceChildren(row);
  }

  const offenseFragment = document.createDocumentFragment();
  [...offenseCounts.entries()]
    .sort(([a], [b]) => {
      const getNumber = (label) =>
        Number(String(label).match(/\d+/)?.[0]) || 999;
      return getNumber(a) - getNumber(b);
    })
    .forEach(([offense, count]) => {
      const row = document.createElement("tr");
      [
        offense,
        String(count.total),
        String(count.eligible),
        String(count.notEligible),
      ].forEach((value) => {
        const cell = document.createElement("td");
        cell.textContent = value;
        row.appendChild(cell);
      });
      offenseFragment.appendChild(row);
    });
  if (els.qualifySummaryOffenseBody) {
    els.qualifySummaryOffenseBody.replaceChildren(offenseFragment);
  }
  if (!offenseCounts.size && els.qualifySummaryOffenseBody) {
    const row = document.createElement("tr");
    const cell = document.createElement("td");
    cell.colSpan = 4;
    cell.className = "qualify-empty";
    cell.textContent = "No records.";
    row.appendChild(cell);
    els.qualifySummaryOffenseBody.replaceChildren(row);
  }
}

async function openQualifyManualEntry() {
  els.qualifyManualEntryForm.reset();
  els.qualifyManualFullName.value = "";
  els.qualifyManualMikaStatus.value = "";
  els.qualifyManualOffenseNumber.value = "";
  els.qualifyManualLeftDays.value = "";
  els.qualifyManualAvailmentDate.value = "";
  els.qualifyManualEligibility.value = "";
  els.qualifyManualEntryMessage.textContent = "";
  els.qualifyManualEntryMessage.className = "form-message";
  els.saveQualifyManualEntryButton.disabled = false;
  els.qualifyManualEntryDialog.showModal();
  els.qualifyManualEmpCode.focus();
}

function closeQualifyManualEntry() {
  if (els.qualifyManualEntryDialog.open) {
    els.qualifyManualEntryDialog.close();
  }
}

async function lookupQualifyManualEmployee() {
  const empCode = els.qualifyManualEmpCode.value.trim().toUpperCase();
  els.qualifyManualFullName.value = "";
  els.qualifyManualMikaStatus.value = "";
  if (!empCode) return;
  try {
    const result = await api("qualifyManualData", {
      mode: "lookup",
      empCode,
    });
    if (els.qualifyManualEmpCode.value.trim().toUpperCase() !== empCode) return;
    els.qualifyManualFullName.value = result.fullname || "";
    els.qualifyManualMikaStatus.value = result.mikaStatus || "";
  } catch (error) {
    els.qualifyManualEntryMessage.textContent =
      error.message || "Could not look up this EMPCODE.";
  }
  updateQualifyManualCalculations();
}

function updateQualifyManualCalculations() {
  const empCode = els.qualifyManualEmpCode.value.trim().toUpperCase();
  const violation = els.qualifyManualViolation.value.trim();
  const dateValue = els.qualifyManualIncidentDate.value;
  if (!empCode || !violation || !dateValue) {
    els.qualifyManualOffenseNumber.value = "";
    els.qualifyManualLeftDays.value = "";
    els.qualifyManualAvailmentDate.value = "";
    els.qualifyManualEligibility.value = "";
    return;
  }
  let count = 0;
  state.qualifyRecords.forEach((record) => {
    if (
      record.empCode === empCode &&
      record.violation.trim().toUpperCase() === violation.trim().toUpperCase()
    ) {
      count += 1;
    }
  });
  state.qualifyManualRecords.slice(2).forEach((row) => {
    if (
      String(row[0] ?? "").trim().toUpperCase() === empCode &&
      String(row[3] ?? "").trim().toUpperCase() === violation.toUpperCase()
    ) {
      count += 1;
    }
  });
  count += 1;
  const incident = parseDashboardDate(dateValue, dateValue);
  if (!incident) return;
  const periodDays = count === 1 ? 60 : count === 2 ? 120 : 180;
  const availment = new Date(
    Date.UTC(
      incident.getUTCFullYear(),
      incident.getUTCMonth(),
      incident.getUTCDate() + periodDays,
    ),
  );
  const today = new Date();
  const todayUtc = Date.UTC(today.getFullYear(), today.getMonth(), today.getDate());
  const leftDays = Math.round((availment.getTime() - todayUtc) / 86400000);
  els.qualifyManualOffenseNumber.value = String(count);
  els.qualifyManualLeftDays.value = leftDays < 0 ? "EXPIRED" : String(leftDays);
  els.qualifyManualAvailmentDate.value = formatDashboardDate(availment);
  els.qualifyManualEligibility.value =
    todayUtc >= availment.getTime() ? "ELIGIBLE" : "NOT ELIGIBLE";
}

async function saveQualifyManualEntry(event) {
  event.preventDefault();
  const empCode = els.qualifyManualEmpCode.value.trim().toUpperCase();
  const violation = els.qualifyManualViolation.value.trim();
  const incidentDate = els.qualifyManualIncidentDate.value;
  if (!empCode || !violation || !incidentDate) {
    els.qualifyManualEntryMessage.textContent =
      "Complete EMPCODE, VIOLATION, and DATE OF INCIDENT.";
    els.qualifyManualEntryMessage.classList.add("error");
    return;
  }
  els.saveQualifyManualEntryButton.disabled = true;
  els.saveQualifyManualEntryButton.textContent = "Saving...";
  try {
    await api("qualifyManualData", {
      mode: "append",
      empCode,
      violation,
      incidentDate,
    });
    closeQualifyManualEntry();
    await loadQualifyManualRecords();
  } catch (error) {
    els.qualifyManualEntryMessage.textContent =
      error.message || "Could not save the manual entry.";
    els.qualifyManualEntryMessage.classList.add("error");
  } finally {
    els.saveQualifyManualEntryButton.disabled = false;
    els.saveQualifyManualEntryButton.textContent = "Add entry";
  }
}

async function loadQualifyManualRecords() {
  els.qualifyManualTableBody.replaceChildren();
  const loadingRow = document.createElement("tr");
  const loadingCell = document.createElement("td");
  loadingCell.colSpan = 10;
  loadingCell.className = "qualify-empty";
  loadingCell.textContent = "Loading manual qualification records...";
  loadingRow.appendChild(loadingCell);
  els.qualifyManualTableBody.appendChild(loadingRow);
  try {
    const result = await api("qualifyManualData", { mode: "read" });
    const rows = Array.isArray(result.values) ? result.values : [];
    state.qualifyManualRecords = rows;
    renderQualifyManualRecords(rows);
  } catch (error) {
    const row = document.createElement("tr");
    const cell = document.createElement("td");
    cell.colSpan = 10;
    cell.className = "qualify-empty qualify-error";
    cell.textContent = error.message || "Could not load manual qualification records.";
    row.appendChild(cell);
    els.qualifyManualTableBody.replaceChildren(row);
  }
}

function renderQualifyManualRecords(rows = state.qualifyManualRecords) {
  const searchTerm = els.qualifyManualSearchInput.value.trim().toLowerCase();
  const dataRows = rows.slice(2);
  const filtered = dataRows.filter((row, index) => {
    const values = [
      row[0], row[1], row[2], row[3],
      row[4], row[5], row[6], row[7], row[8],
    ];
    if (!searchTerm) return true;
    return values.some((value) =>
      String(value ?? "").toLowerCase().includes(searchTerm)
    );
  });
  els.qualifyManualTableBody.replaceChildren();
  if (!filtered.length) {
    const row = document.createElement("tr");
    const cell = document.createElement("td");
    cell.colSpan = 10;
    cell.className = "qualify-empty";
    cell.textContent = searchTerm
      ? "No matching manual qualification records."
      : "No manual qualification records.";
    row.appendChild(cell);
    els.qualifyManualTableBody.appendChild(row);
    return;
  }
  const fragment = document.createDocumentFragment();
  filtered.forEach((row, filteredIndex) => {
    const originalIndex = dataRows.indexOf(row);
    const tableRow = document.createElement("tr");
    for (let index = 0; index < 9; index += 1) {
      const cell = document.createElement("td");
      let value = String(row[index] ?? "");
      if (index === 4 && value) {
        const date = parseDashboardDate(value, value);
        if (date) value = formatDashboardDate(date);
      }
      if (index === 7 && value) {
        const date = parseDashboardDate(value, value);
        if (date) value = formatDashboardDate(date);
      }
      cell.textContent = value;
      if (value === "ELIGIBLE") cell.className = "qualify-eligible";
      if (value === "NOT ELIGIBLE") cell.className = "qualify-not-eligible";
      tableRow.appendChild(cell);
    }
    const actionCell = document.createElement("td");
    const deleteButton = document.createElement("button");
    deleteButton.type = "button";
    deleteButton.className = "row-action delete";
    deleteButton.title = "Delete manual entry";
    deleteButton.setAttribute("aria-label", "Delete manual entry");
    deleteButton.innerHTML =
      `<svg viewBox="0 0 24 24" aria-hidden="true"><path d="M4 7h16"/><path d="M10 11v6M14 11v6"/><path d="m6 7 1 14h10l1-14M9 7V4h6v3"/></svg>`;
    deleteButton.addEventListener("click", () =>
      deleteQualifyManualEntry(
        originalIndex + 3,
        String(row[0] ?? "").trim(),
        String(row[3] ?? "").trim(),
      )
    );
    actionCell.appendChild(deleteButton);
    tableRow.appendChild(actionCell);
    fragment.appendChild(tableRow);
  });
  els.qualifyManualTableBody.replaceChildren(fragment);
}

async function deleteQualifyManualEntry(rowNumber, empCode = "", violation = "") {
  const confirmed = await confirmModal(
    "Delete this manual qualification entry?",
  );
  if (!confirmed) return;
  try {
    await api("qualifyManualData", {
      mode: "delete",
      rowNumber,
      empCode,
      violation,
    });
    await loadQualifyManualRecords();
  } catch (error) {
    toast(error.message || "Could not delete the manual entry.");
  }
}

function renderQualifyRecords() {
  const searchTerm = els.qualifySearchInput.value.trim().toLowerCase();
  const filtered = state.qualifyRecords.filter((record) => {
    if (!searchTerm) return true;
    return [
      record.empCode,
      record.fullName,
      record.mikaStatus,
      record.violation,
      record.incidentDate ? formatDashboardDate(record.incidentDate) : "",
      String(record.offenseNumber),
      record.leftDays,
      record.availmentDate ? formatDashboardDate(record.availmentDate) : "",
      record.eligibility,
    ].some((value) =>
      String(value ?? "").toLowerCase().includes(searchTerm)
    );
  });

  els.qualifyTableBody.replaceChildren();
  if (!state.qualifyRecords.length) {
    const row = document.createElement("tr");
    const cell = document.createElement("td");
    cell.colSpan = 9;
    cell.className = "qualify-empty";
    cell.textContent = "No qualification records.";
    row.appendChild(cell);
    els.qualifyTableBody.appendChild(row);
    return;
  }
  if (!filtered.length) {
    const row = document.createElement("tr");
    const cell = document.createElement("td");
    cell.colSpan = 9;
    cell.className = "qualify-empty";
    cell.textContent = "No matching qualification records.";
    row.appendChild(cell);
    els.qualifyTableBody.appendChild(row);
    return;
  }

  const fragment = document.createDocumentFragment();
  filtered.forEach((record) => {
    const row = document.createElement("tr");
    [
      record.empCode,
      record.fullName,
      record.mikaStatus,
      record.violation,
      record.incidentDate ? formatDashboardDate(record.incidentDate) : "",
      String(record.offenseNumber),
      record.leftDays,
      record.availmentDate ? formatDashboardDate(record.availmentDate) : "",
      record.eligibility,
    ].forEach((value) => {
      const cell = document.createElement("td");
      cell.textContent = value;
      if (value === "ELIGIBLE") cell.className = "qualify-eligible";
      if (value === "NOT ELIGIBLE") cell.className = "qualify-not-eligible";
      row.appendChild(cell);
    });
    fragment.appendChild(row);
  });
  els.qualifyTableBody.replaceChildren(fragment);
}

async function loadQualifyRecords() {
  state.qualifyRecords = [];
  els.qualifyTableBody.replaceChildren();
  const loadingRow = document.createElement("tr");
  const loadingCell = document.createElement("td");
  loadingCell.colSpan = 9;
  loadingCell.className = "qualify-empty";
  loadingCell.textContent = "Loading qualification records...";
  loadingRow.appendChild(loadingCell);
  els.qualifyTableBody.appendChild(loadingRow);

  try {
    const qualifyData = await api("qualifyRecords", {
      sheetName: state.sheetName,
    });
    const idrData = {
      values: qualifyData.idrValues,
      rawValues: qualifyData.idrRawValues,
    };
    const mikaData = {
      values: qualifyData.mikaValues,
      rawValues: qualifyData.mikaRawValues,
    };
    const idrValues = Array.isArray(idrData?.values) ? idrData.values : [];
    const mikaValues = Array.isArray(mikaData?.values) ? mikaData.values : [];
    const idrRawValues = Array.isArray(idrData?.rawValues)
      ? idrData.rawValues
      : idrValues;
    const mikaRawValues = Array.isArray(mikaData?.rawValues)
      ? mikaData.rawValues
      : mikaValues;

    const idrHeaderRow = detectHeaderRow(idrValues);
    const mikaHeaderRow = detectHeaderRow(mikaValues);
    const idrHeaders = idrHeaderRow
      ? idrValues[idrHeaderRow - 1].map((value) => String(value ?? "").trim())
      : [];
    const mikaHeaders = mikaHeaderRow
      ? mikaValues[mikaHeaderRow - 1].map((value) => String(value ?? "").trim())
      : [];
    const idrColumn = (aliases, fallbackIndex) => {
      const index = idrHeaders.findIndex((header) =>
        aliases.some((alias) => normalizeHeader(header) === normalizeHeader(alias))
      );
      return index >= 0 ? index : fallbackIndex;
    };
    const mikaStatusColumn = mikaHeaders.findIndex((header) =>
      normalizeHeader(header) === "mikastatus"
    );
    const mikaEmpCodeColumn = mikaHeaders.findIndex((header) =>
      ["empcode", "emploc", "empcode", "employeecode"].includes(
        normalizeHeader(header),
      )
    );
    const empCodeIndex = 1;
    const fullNameIndex = 2;
    const violationIndex = 10;
    const incidentDateIndex = 5;
    const mikaEmpIndex = 0;
    const mikaStatusIndex = 4;

    const mikaStatusByCode = new Map();
    mikaValues.forEach((row) => {
      const empCode = String(row[mikaEmpIndex] ?? "").trim().toUpperCase();
      if (!empCode || mikaStatusByCode.has(empCode)) return;
      mikaStatusByCode.set(
        empCode,
        String(row[mikaStatusIndex] ?? "").trim().toUpperCase(),
      );
    });

    const offenseCounts = new Map();
    const records = [];
    idrValues.slice(9).forEach((row, indexInSlicedRows) => {
      const offset = indexInSlicedRows + 9;
      const rawRow = idrRawValues[
        offset
      ] || row;
      const empCode = String(row[empCodeIndex] ?? "").trim().toUpperCase();
      const fullName = String(row[fullNameIndex] ?? "").trim();
      const violation = String(row[violationIndex] ?? "").trim();
      const idrStatus = String(row[17] ?? "").trim().toUpperCase();
      if (
        !idrStatus.includes("PENDIN") &&
        !idrStatus.includes("ON GOING")
      ) return;
      if (!empCode || !violation) return;

      const pairKey = `${empCode}\u001f${violation.toUpperCase()}`;
      const offenseNumber = (offenseCounts.get(pairKey) || 0) + 1;
      offenseCounts.set(pairKey, offenseNumber);

      const incidentDate = parseDashboardDate(
        row[incidentDateIndex],
        rawRow[incidentDateIndex],
      );
      const periodDays = offenseNumber === 1
        ? 60
        : offenseNumber === 2
        ? 120
        : 180;
      let availmentDate = null;
      let leftDays = "";
      let eligibility = "NOT ELIGIBLE";
      if (incidentDate) {
        availmentDate = new Date(
          Date.UTC(
            incidentDate.getUTCFullYear(),
            incidentDate.getUTCMonth(),
            incidentDate.getUTCDate() + periodDays,
          ),
        );
        const today = new Date();
        const todayUtc = Date.UTC(
          today.getFullYear(),
          today.getMonth(),
          today.getDate(),
        );
        const leftDayCount = Math.round(
          (availmentDate.getTime() - todayUtc) / 86400000,
        );
        leftDays = leftDayCount < 0 ? "EXPIRED" : String(leftDayCount);
        eligibility = todayUtc >= availmentDate.getTime()
          ? "ELIGIBLE"
          : "NOT ELIGIBLE";
      }

      records.push({
        empCode,
        fullName,
        mikaStatus: mikaStatusByCode.get(empCode) || "",
        violation,
        incidentDate,
        offenseNumber,
        leftDays,
        availmentDate,
        eligibility,
      });
    });

    state.qualifyRecords = records;
    renderQualifyRecords();
  } catch (error) {
    const row = document.createElement("tr");
    const cell = document.createElement("td");
    cell.colSpan = 9;
    cell.className = "qualify-empty qualify-error";
    cell.textContent = error.message || "Could not load qualification records.";
    row.appendChild(cell);
    els.qualifyTableBody.replaceChildren(row);
  }
}

async function signOut() {
  const { error } = await window.madamSupabase.auth.signOut();
  if (error) {
    toast(error.message || "Could not sign out.");
    return;
  }
  window.location.replace("./login.html");
}

function openChangePasswordDialog() {
  els.changePasswordForm.reset();
  els.changePasswordMessage.textContent = "";
  els.changePasswordMessage.classList.remove("error", "success");
  els.changePasswordDialog.showModal();
  els.currentPasswordInput.focus();
}

async function changeOwnPassword(event) {
  event.preventDefault();
  els.changePasswordMessage.textContent = "";
  els.changePasswordMessage.classList.remove("error", "success");
  const currentPassword = els.currentPasswordInput.value;
  const newPassword = els.newAccountPasswordInput.value;
  const confirmation = els.confirmAccountPasswordInput.value;
  if (newPassword.length < 6 || newPassword.length > 72) {
    els.changePasswordMessage.textContent =
      "Use a new password with 6–72 characters.";
    els.changePasswordMessage.classList.add("error");
    return;
  }
  if (newPassword !== confirmation) {
    els.changePasswordMessage.textContent =
      "The new passwords do not match.";
    els.changePasswordMessage.classList.add("error");
    return;
  }
  if (newPassword === currentPassword) {
    els.changePasswordMessage.textContent =
      "Choose a new password different from your current password.";
    els.changePasswordMessage.classList.add("error");
    return;
  }
  if (!state.user?.email) {
    els.changePasswordMessage.textContent =
      "Your signed-in account is unavailable. Sign in again and retry.";
    els.changePasswordMessage.classList.add("error");
    return;
  }

  state.changingPassword = true;
  els.submitChangePasswordButton.disabled = true;
  els.cancelChangePasswordButton.disabled = true;
  els.closeChangePasswordButton.disabled = true;
  els.submitChangePasswordButton.textContent = "Updating...";
  try {
    const { error: verificationError } = await window.madamSupabase.auth
      .signInWithPassword({
        email: state.user.email,
        password: currentPassword,
      });
    if (verificationError) {
      if (/invalid login credentials/i.test(verificationError.message)) {
        throw new Error("Your current password is incorrect.");
      }
      throw verificationError;
    }
    const { error: updateError } = await window.madamSupabase.auth.updateUser({
      password: newPassword,
    });
    if (updateError) throw updateError;
    els.changePasswordForm.reset();
    els.changePasswordMessage.textContent = "Your password was updated.";
    els.changePasswordMessage.classList.add("success");
  } catch (error) {
    els.changePasswordMessage.textContent =
      error.message || "Could not update your password.";
    els.changePasswordMessage.classList.add("error");
  } finally {
    state.changingPassword = false;
    els.submitChangePasswordButton.disabled = false;
    els.cancelChangePasswordButton.disabled = false;
    els.closeChangePasswordButton.disabled = false;
    els.submitChangePasswordButton.textContent = "Update password";
    applyPendingAppUpdate();
  }
}

function getMasterlistColumns() {
  return getMappedColumns(MASTERLIST_SUMMARY_COLUMNS);
}

function getTardinessSummaryColumns() {
  return getMappedColumns(TARDINESS_SUMMARY_COLUMNS);
}

function getTardinessColumnIndex(aliases) {
  const normalizedAliases = new Set(aliases.map(normalizeHeader));
  const indexes = state.headers.flatMap((header, index) =>
    normalizedAliases.has(normalizeHeader(header)) ? [index] : []
  );
  return indexes.length === 1 ? indexes[0] : -1;
}

function getAttendanceMasterlistColumns() {
  const mappedColumns = getMappedColumns(ATTENDANCE_MASTERLIST_COLUMNS);
  const baseColumns = isAttendanceGroupedDateSheet()
    ? mappedColumns.filter((column) => column.label !== "SHIFT")
    : mappedColumns;
  return [...baseColumns, ...getAttendanceVisibleDateColumns()];
}

function isAttendanceCrossTrainingSheet() {
  return isAttendanceDashboard() &&
    normalizeHeader(state.sheetName) === "attendancecrosstraining";
}

function isAttendanceManningSheet() {
  return isAttendanceDashboard() &&
    ["manning", "manningsheet"].includes(normalizeHeader(state.sheetName));
}

function isMainFileConsolidatedAttendanceSheet() {
  return isAttendanceDashboard() && isMainFileSource() &&
    normalizeHeader(state.sheetName) === "attendance";
}

function isAttendanceGroupedDateSheet() {
  const sheetName = normalizeHeader(state.sheetName);
  return isAttendanceDashboard() && (
    [
      "attendancecrosstraining",
      "attendancereliever",
      "manning",
      "manningsheet",
    ].includes(sheetName) || isMainFileConsolidatedAttendanceSheet()
  );
}

function getAttendanceDateFields() {
  if (
    isAttendanceManningSheet() ||
    isMainFileConsolidatedAttendanceSheet()
  ) return ATTENDANCE_MANNING_FIELDS;
  return normalizeHeader(state.sheetName) === "attendancereliever"
    ? ATTENDANCE_RELIEVER_FIELDS
    : ATTENDANCE_CROSS_TRAINING_FIELDS;
}

function getAttendanceDateColumnStartIndex() {
  return isAttendanceGroupedDateSheet()
    ? ATTENDANCE_GROUPED_DATE_COLUMN_START_INDEX
    : ATTENDANCE_DATE_COLUMN_START_INDEX;
}

function getAttendanceDateFieldLayouts() {
  if (!isAttendanceGroupedDateSheet()) return [getAttendanceDateFields()];
  if (
    isAttendanceManningSheet() ||
    isMainFileConsolidatedAttendanceSheet()
  ) {
    return [
      ATTENDANCE_MANNING_FIELDS,
      ATTENDANCE_MANNING_SHIFT_ONLY_FIELDS,
      ATTENDANCE_MANNING_STATUS_ONLY_FIELDS,
    ];
  }
  const legacyFields = normalizeHeader(state.sheetName) === "attendancereliever"
    ? ATTENDANCE_RELIEVER_LEGACY_FIELDS
    : ATTENDANCE_CROSS_TRAINING_LEGACY_FIELDS;
  return [getAttendanceDateFields(), legacyFields];
}

function getAttendanceDateFieldsForGroup(index, subheaderRow) {
  return getAttendanceDateFieldLayouts().find((fields) =>
    fields.every(({ label, offset }) =>
      normalizeHeader(subheaderRow[index + offset]) === normalizeHeader(label)
    )
  ) || null;
}

function getAttendanceDateSubheaderRowNumber() {
  if (!isAttendanceGroupedDateSheet() || !state.headerRowNumber) return -1;
  const groupedDate = getStructuredAttendanceDateGroups()[0];
  if (groupedDate) return groupedDate.subheaderRowNumber;
  const subheaderRow = state.rawRows[state.headerRowNumber] || [];
  const hasDateSubheaders = getAttendanceDateColumns().some(({ index }) =>
    getAttendanceDateFieldsForGroup(index, subheaderRow)
  );
  const firstDateColumnIndex = getAttendanceDateColumnStartIndex();
  const hasStandaloneSubheaders = Array.from(
    {
      length: Math.max(
        0,
        getAttendanceDateColumnEndIndex() -
          firstDateColumnIndex + 1,
      ),
    },
    (_, offset) => offset + firstDateColumnIndex,
  ).some((index) => getAttendanceDateFieldsForGroup(index, subheaderRow));
  return hasDateSubheaders || hasStandaloneSubheaders
    ? state.headerRowNumber + 1
    : -1;
}

function getAttendanceDateColumnEndIndex() {
  let lastColumnIndex = Math.max(
    getAttendanceDateColumnStartIndex() - 1,
    state.headers.length - 1,
  );
  const rowsToScan = Math.min(
    Math.max(state.displayRows.length, state.rawRows.length),
    50,
  );
  for (let rowIndex = 0; rowIndex < rowsToScan; rowIndex += 1) {
    lastColumnIndex = Math.max(
      lastColumnIndex,
      (state.displayRows[rowIndex] || []).length - 1,
      (state.rawRows[rowIndex] || []).length - 1,
    );
  }
  return lastColumnIndex;
}

function getAttendanceDateColumns() {
  const rawHeaderRow = state.rawRows[state.headerRowNumber - 1] || [];
  const firstDateColumnIndex = isAttendanceGroupedDateSheet()
    ? getAttendanceDateColumnStartIndex()
    : 5;
  const lastDateColumnIndex = isAttendanceGroupedDateSheet()
    ? getAttendanceDateColumnEndIndex()
    : ATTENDANCE_MAX_COLUMN_INDEX;
  const baseColumnIndexes = new Set(
    getMappedColumns(ATTENDANCE_MASTERLIST_COLUMNS)
      .map((column) => column.index)
      .filter((index) => index >= 0),
  );
  return state.headers.flatMap((label, index) => {
    if (
      baseColumnIndexes.has(index) ||
      index < firstDateColumnIndex ||
      index > lastDateColumnIndex
    ) {
      return [];
    }
    const date = parseAttendanceDateHeader(label, rawHeaderRow[index]);
    if (!date) return [];
    return [{
      label,
      index,
      date,
      isoDate: date.toISOString().slice(0, 10),
    }];
  });
}

const PHILIPPINE_FIXED_HOLIDAYS = {
  "01-01": { name: "New Year's Day", type: "regular" },
  "04-09": { name: "Araw ng Kagitingan", type: "regular" },
  "05-01": { name: "Labor Day", type: "regular" },
  "06-12": { name: "Independence Day", type: "regular" },
  "08-21": { name: "Ninoy Aquino Day", type: "special" },
  "11-01": { name: "All Saints' Day", type: "special" },
  "11-30": { name: "Bonifacio Day", type: "regular" },
  "12-08": {
    name: "Feast of the Immaculate Conception",
    type: "special",
  },
  "12-25": { name: "Christmas Day", type: "regular" },
  "12-30": { name: "Rizal Day", type: "regular" },
};

const PHILIPPINE_HOLIDAY_DATE_OVERRIDES = {
  "2026-02-17": { name: "Chinese New Year", type: "special" },
  "2026-03-20": { name: "Eid'l Fitr", type: "regular" },
  "2026-05-27": { name: "Eid'l Adha", type: "regular" },
  "2026-11-02": { name: "All Souls' Day", type: "special" },
  "2026-12-24": { name: "Christmas Eve", type: "special" },
  "2026-12-31": { name: "Last Day of the Year", type: "special" },
  "2027-02-06": { name: "Chinese New Year", type: "special" },
  "2027-11-02": { name: "All Souls' Day", type: "special" },
  "2027-12-24": { name: "Christmas Eve", type: "special" },
  "2027-12-31": { name: "Last Day of the Year", type: "special" },
};

function getEasterSundayUtc(year) {
  const a = year % 19;
  const b = Math.floor(year / 100);
  const c = year % 100;
  const d = Math.floor(b / 4);
  const e = b % 4;
  const f = Math.floor((b + 8) / 25);
  const g = Math.floor((b - f + 1) / 3);
  const h = (19 * a + b - d - g + 15) % 30;
  const i = Math.floor(c / 4);
  const k = c % 4;
  const l = (32 + 2 * e + 2 * i - h - k) % 7;
  const m = Math.floor((a + 11 * h + 22 * l) / 451);
  const month = Math.floor((h + l - 7 * m + 114) / 31);
  const day = ((h + l - 7 * m + 114) % 31) + 1;
  return new Date(Date.UTC(year, month - 1, day));
}

function getPhilippineHoliday(isoDate) {
  if (!isoDate) return null;
  const date = new Date(`${isoDate}T00:00:00Z`);
  if (Number.isNaN(date.getTime())) return null;

  const exactHoliday = PHILIPPINE_HOLIDAY_DATE_OVERRIDES[isoDate];
  if (exactHoliday) return exactHoliday;

  const fixedHoliday = PHILIPPINE_FIXED_HOLIDAYS[isoDate.slice(5)];
  if (fixedHoliday) return fixedHoliday;

  if (
    date.getUTCMonth() === 7 &&
    date.getUTCDay() === 1 &&
    date.getUTCDate() > 24
  ) {
    return { name: "National Heroes Day", type: "regular" };
  }

  const easterSunday = getEasterSundayUtc(date.getUTCFullYear());
  const daysBeforeEaster = Math.round(
    (easterSunday.getTime() - date.getTime()) / 86400000,
  );
  if (daysBeforeEaster === 3) {
    return { name: "Maundy Thursday", type: "regular" };
  }
  if (daysBeforeEaster === 2) {
    return { name: "Good Friday", type: "regular" };
  }
  if (daysBeforeEaster === 1) {
    return { name: "Black Saturday", type: "special" };
  }

  return null;
}

function getStructuredAttendanceDateGroups() {
  if (!isAttendanceGroupedDateSheet()) return [];
  const groups = [];
  const rowsToScan = Math.min(state.rawRows.length - 1, 50);
  for (let rowIndex = 0; rowIndex < rowsToScan; rowIndex += 1) {
    const dateRow = state.displayRows[rowIndex] || [];
    const rawDateRow = state.rawRows[rowIndex] || [];
    const subheaderRow = state.displayRows[rowIndex + 1] || [];
    for (
      let index = getAttendanceDateColumnStartIndex();
      index <= getAttendanceDateColumnEndIndex();
      index += 1
    ) {
      const rawValue = rawDateRow[index];
      const label = String(dateRow[index] ?? rawValue ?? "");
      const date = parseAttendanceDateHeader(dateRow[index], rawValue);
      if (!date) continue;
      const attendanceDateFields = getAttendanceDateFieldsForGroup(
        index,
        subheaderRow,
      );
      if (!attendanceDateFields) continue;
      groups.push({
        label,
        rawValue,
        index,
        date,
        isoDate: date.toISOString().slice(0, 10),
        subheaderRowNumber: rowIndex + 2,
        columns: attendanceDateFields.map((field) => ({
          label,
          rawValue,
          index: index + field.offset,
          date,
          isoDate: date.toISOString().slice(0, 10),
          field: field.field,
          fieldLabel: field.label,
          groupStartIndex: index,
        })),
      });
    }
  }
  return groups;
}

function getAttendanceDateGroups() {
  if (!isAttendanceGroupedDateSheet() || !state.headerRowNumber) return [];
  const groups = getStructuredAttendanceDateGroups();
  const structuredIndexes = new Set(groups.map(({ index }) => index));
  const rawHeaderRow = state.rawRows[state.headerRowNumber - 1] || [];
  const legacyGroups = getAttendanceDateColumns()
    .filter(({ index }) => !structuredIndexes.has(index))
    .map((dateColumn) => ({
      ...dateColumn,
      rawValue: rawHeaderRow[dateColumn.index],
      columns: [{
        ...dateColumn,
        field: "astat",
        fieldLabel: "A.STAT",
        groupStartIndex: dateColumn.index,
      }],
    }));
  return [...groups, ...legacyGroups];
}

function getAttendanceVisibleDateGroups() {
  const fromDate = parseDashboardDate(
    els.attendanceFromDate.value,
    els.attendanceFromDate.value,
  );
  const toDate = parseDashboardDate(
    els.attendanceToDate.value,
    els.attendanceToDate.value,
  );
  if (!fromDate && !toDate) return [];

  if (fromDate && toDate && fromDate > toDate) return [];
  const existingDateGroups = getAttendanceDateGroups();
  const matchesRange = (date) =>
    (!fromDate || date >= fromDate) && (!toDate || date <= toDate);
  return existingDateGroups
    .filter(({ date }) => matchesRange(date))
    .sort((first, second) => first.date - second.date);
}

function getAttendanceVisibleDateColumns() {
  if (isAttendanceGroupedDateSheet()) {
    return getAttendanceVisibleDateGroups().flatMap(({ columns }) => columns);
  }

  const existingDateColumns = getAttendanceDateColumns();
  const fromDate = parseDashboardDate(
    els.attendanceFromDate.value,
    els.attendanceFromDate.value,
  );
  const toDate = parseDashboardDate(
    els.attendanceToDate.value,
    els.attendanceToDate.value,
  );
  if (!fromDate && !toDate) return [];

  const matchesRange = (date) =>
    (!fromDate || date >= fromDate) && (!toDate || date <= toDate);
  return existingDateColumns.filter(({ date }) => matchesRange(date)).map(
    (column) => ({
      ...column,
      field: "astat",
      fieldLabel: "A.STAT",
      groupStartIndex: column.index,
    }),
  );
}

function getMfrAttendanceDateGroups() {
  if (isAttendanceGroupedDateSheet()) return getAttendanceDateGroups();
  return getAttendanceDateColumns().map((column) => ({
    ...column,
    columns: [{
      ...column,
      field: "astat",
      fieldLabel: "A.STAT",
      groupStartIndex: column.index,
    }],
  }));
}

function normalizeMfrStatus(value) {
  const status = String(value ?? "").trim().replace(/\s+/g, " ").toUpperCase();
  return status === "✓" || status === "CHECK" ? "√" : status;
}

function normalizeMfrShift(value) {
  const shift = normalizeHeader(value);
  if (["am", "amshift", "shiftam"].includes(shift)) return "AM";
  if (["pm", "pmshift", "shiftpm"].includes(shift)) return "PM";
  return "";
}

function parseMfrAttendanceSheet(source, sheetName, payload) {
  const values = Array.isArray(payload?.values) ? payload.values : [];
  const rawValues = Array.isArray(payload?.rawValues)
    ? payload.rawValues
    : values;
  const headerRowNumber = detectHeaderRow(values);
  if (!headerRowNumber) {
    throw new Error(`Could not find a header row in "${sheetName}".`);
  }

  const previousState = {
    activeDashboard: state.activeDashboard,
    sheetName: state.sheetName,
    headerRowNumber: state.headerRowNumber,
    headers: state.headers,
    displayRows: state.displayRows,
    rawRows: state.rawRows,
  };
  try {
    state.activeDashboard = "attendance";
    state.sheetName = sheetName;
    state.headerRowNumber = headerRowNumber;
    state.headers = values[headerRowNumber - 1] || [];
    state.displayRows = values;
    state.rawRows = rawValues;

    const mappedColumns = getMappedColumns(ATTENDANCE_MASTERLIST_COLUMNS);
    const empCodeIndex = mappedColumns.find((column) =>
      column.label === "EMPCODE"
    ).index;
    const nameIndex = mappedColumns.find((column) =>
      column.label === "FULL NAME"
    ).index;
    if (empCodeIndex < 0 && nameIndex < 0) {
      throw new Error(`"${sheetName}" is missing an employee code or name column.`);
    }

    const areaIndex = mappedColumns.find((column) =>
      column.label === "AREA"
    ).index;
    const positionIndex = mappedColumns.find((column) =>
      column.label === "POSITION"
    ).index;
    const shiftIndex = mappedColumns.find((column) =>
      column.label === "SHIFT"
    ).index;
    const dateGroups = getMfrAttendanceDateGroups();
    const aStatDates = dateGroups
      .filter((group) =>
        group.columns.some((column) =>
          normalizeHeader(column.field) === "astat"
        )
      )
      .map((group) => group.isoDate);
    const subheaderRowNumber = getAttendanceDateSubheaderRowNumber();
    const normalizedSheetName = normalizeHeader(sheetName);
    const kind = normalizedSheetName.includes("crosstraining")
      ? "cross"
      : normalizedSheetName.includes("reliever")
        ? "reliever"
        : "roster";
    const rows = [];

    for (let rowIndex = headerRowNumber; rowIndex < values.length; rowIndex += 1) {
      const rowNumber = rowIndex + 1;
      if (rowNumber === subheaderRowNumber) continue;
      const row = values[rowIndex] || [];
      const empCode = empCodeIndex >= 0
        ? String(row[empCodeIndex] ?? "").trim()
        : "";
      const name = nameIndex >= 0
        ? String(row[nameIndex] ?? "").trim()
        : "";
      if (!empCode && !name) continue;

      const byDate = new Map();
      dateGroups.forEach((group) => {
        const statusColumn = group.columns.find((column) =>
          normalizeHeader(column.field) === "astat"
        );
        if (!statusColumn) return;
        const shiftColumn = group.columns.find((column) =>
          normalizeHeader(column.field) === "shift"
        );
        const areaField = kind === "cross"
          ? "areaofcrosstrain"
          : kind === "reliever"
            ? "areaofreliever"
            : "";
        const assignedAreaColumn = areaField
          ? group.columns.find((column) =>
            normalizeHeader(column.field) === areaField
          )
          : null;
        byDate.set(group.isoDate, {
          status: normalizeMfrStatus(row[statusColumn.index]),
          shift: shiftColumn
            ? String(row[shiftColumn.index] ?? "").trim()
            : "",
          area: assignedAreaColumn
            ? String(row[assignedAreaColumn.index] ?? "").trim()
            : "",
        });
      });

      rows.push({
        empCode,
        name,
        area: areaIndex >= 0 ? String(row[areaIndex] ?? "").trim() : "",
        position: positionIndex >= 0
          ? String(row[positionIndex] ?? "").trim()
          : "",
        shift: shiftIndex >= 0 ? String(row[shiftIndex] ?? "").trim() : "",
        byDate,
      });
    }

    return {
      category: source.category,
      sourceName: source.spreadsheetName || source.category,
      sheetName,
      kind,
      aStatDates: [...new Set(aStatDates)],
      rows,
      dates: [...new Set(dateGroups.map((group) => group.isoDate))],
    };
  } finally {
    Object.assign(state, previousState);
  }
}

function getMfrAttendanceRequests() {
  const requests = [];
  const seen = new Set();
  state.sources.forEach((source) => {
    if (dashboardKey(source.category) !== "attendance") return;
    const isSharedCrossRelieverSource =
      normalizeHeader(source.spreadsheetName) ===
      "crosstraineerelievergenworkerrelieverflo";
    (source.allowedSheets || []).forEach((sheetName) => {
      const isMovedCrossRelieverTab = [
        "attendancecrosstraining",
        "attendancereliever",
      ].includes(normalizeHeader(sheetName));
      if (isMovedCrossRelieverTab && !isSharedCrossRelieverSource) return;
      const key = `${source.spreadsheetId}\u0000${sheetName}`;
      if (seen.has(key)) return;
      seen.add(key);
      requests.push({ source, sheetName });
    });
  });
  return requests;
}

function getMfrPlantillaRequests() {
  const requests = [];
  const seen = new Set();
  state.sources.forEach((source) => {
    if (dashboardKey(source.category) !== "manning") return;
    (source.allowedSheets || []).forEach((sheetName) => {
      if (!["manning", "manningsheet"].includes(normalizeHeader(sheetName))) {
        return;
      }
      const key = `${source.spreadsheetId}\u0000${sheetName}`;
      if (seen.has(key)) return;
      seen.add(key);
      requests.push({ source, sheetName });
    });
  });
  return requests;
}

function getMfrTardinessRequests() {
  const requests = [];
  const seen = new Set();
  state.sources.forEach((source) => {
    if (dashboardKey(source.category) !== "dashboard 2") return;
    (source.allowedSheets || []).forEach((sheetName) => {
      const key = `${source.spreadsheetId}\u0000${sheetName}`;
      if (seen.has(key)) return;
      seen.add(key);
      requests.push({ source, sheetName });
    });
  });
  return requests;
}

function parseMfrTardinessSheet(sheetName, payload) {
  const values = Array.isArray(payload?.values) ? payload.values : [];
  const rawValues = Array.isArray(payload?.rawValues)
    ? payload.rawValues
    : values;
  const headerRowNumber = detectHeaderRow(values);
  if (!headerRowNumber) {
    throw new Error(`Could not find a header row in "${sheetName}".`);
  }

  const headers = values[headerRowNumber - 1] || [];
  const dateIndexes = headers.flatMap((header, index) =>
    normalizeHeader(header) === "date" ? [index] : []
  );
  const lateMinutesIndexes = headers.flatMap((header, index) =>
    normalizeHeader(header) === "lateperminute" ? [index] : []
  );
  const dateIndex = dateIndexes[0] ?? -1;
  const lateMinutesIndex = lateMinutesIndexes[0] ?? -1;
  const empCodeIndex = headers.findIndex((header) =>
    ["empcode", "employeecode", "empid"].includes(normalizeHeader(header))
  );
  const fullNameIndex = headers.findIndex((header) =>
    ["fullname", "employeename", "name"].includes(normalizeHeader(header))
  );
  if (dateIndexes.length !== 1 || lateMinutesIndexes.length !== 1) {
    const invalidColumns = [
      dateIndexes.length !== 1 ? "DATE" : "",
      lateMinutesIndexes.length !== 1 ? "LATE PER MINUTE" : "",
    ].filter(Boolean);
    throw new Error(
      `"${sheetName}" has missing or duplicate required column(s): ${invalidColumns.join(", ")}.`,
    );
  }

  const dailyTotals = new Map();
  for (let rowIndex = headerRowNumber; rowIndex < values.length; rowIndex += 1) {
    const row = values[rowIndex] || [];
    const rawRow = rawValues[rowIndex] || [];
    const lateMinutesValue = String(row[lateMinutesIndex] ?? "").trim();
    const hasEmployee = [empCodeIndex, fullNameIndex].some((index) =>
      index >= 0 && String(row[index] ?? "").trim()
    );
    if (!hasEmployee && !lateMinutesValue) continue;

    const date = parseDashboardDate(
      row[dateIndex],
      rawRow[dateIndex] ?? row[dateIndex],
    );
    if (!date) {
      throw new Error(
        `"${sheetName}" row ${rowIndex + 1} has a tardiness record but no valid DATE.`,
      );
    }
    let lateMinutes = 0;
    if (lateMinutesValue) {
      const normalizedMinutes = lateMinutesValue.replace(/,/g, "");
      const directMinutes = Number(normalizedMinutes);
      const matchedMinutes = normalizedMinutes.match(/-?\d+(?:\.\d+)?/);
      lateMinutes = Number.isFinite(directMinutes)
        ? directMinutes
        : matchedMinutes
          ? Number(matchedMinutes[0])
          : NaN;
      if (!Number.isFinite(lateMinutes) || lateMinutes < 0) {
        throw new Error(
          `"${sheetName}" row ${rowIndex + 1} has an invalid LATE PER MINUTE value.`,
        );
      }
    }
    const isoDate = mfrDateToIso(date);
    const totals = dailyTotals.get(isoDate) || {
      manpowerLate: 0,
      minutesLate: 0,
    };
    totals.manpowerLate += 1;
    totals.minutesLate += lateMinutes;
    dailyTotals.set(isoDate, totals);
  }
  return dailyTotals;
}

async function loadMfrValuesBatch(source, requests) {
  try {
    return await api("mfrValuesBatch", {
      category: source.category,
      spreadsheetId: source.spreadsheetId,
      sheetNames: requests.map((request) => request.sheetName),
    });
  } catch (error) {
    if (
      !(error instanceof Error) ||
      error.message !== "Unsupported spreadsheet action."
    ) {
      throw error;
    }

    const results = await Promise.all(requests.map(async (request) => {
      try {
        const payload = await api("values", {
          category: source.category,
          spreadsheetId: source.spreadsheetId,
          sheetName: request.sheetName,
        });
        return { sheetName: request.sheetName, payload };
      } catch (fallbackError) {
        return {
          sheetName: request.sheetName,
          error: fallbackError instanceof Error
            ? fallbackError.message
            : String(fallbackError),
        };
      }
    }));
    const sheets = {};
    const errors = {};
    results.forEach((result) => {
      if (result.error) {
        errors[result.sheetName] = result.error;
      } else {
        sheets[result.sheetName] = result.payload;
      }
    });
    return { sheets, errors };
  }
}

async function loadMfrAttendanceData() {
  const loadToken = ++state.mfrLoadToken;
  const attendanceRequests = getMfrAttendanceRequests();
  const tardinessRequests = getMfrTardinessRequests();
  state.mfrLoading = true;
  state.mfrAttendanceSheets = [];
  state.mfrTardinessByDate = new Map();
  state.mfrTardinessSourceCount = 0;
  state.mfrRequiredTotal = 0;
  state.mfrRequiredLoaded = false;
  state.mfrAvailableDates = [];
  updateMfrWeeklyHeadcount();
  setMfrNotice("");
  setMfrLoadingProgress(0, 0, true);
  els.mfrFromDateFilter.disabled = true;
  els.mfrToDateFilter.disabled = true;
  els.mfrRefreshButton.disabled = true;
  renderMfrReport();

  const loadedSheets = [];
  const tardinessByDate = new Map();
  let loadedTardinessSheets = 0;
  const loadErrors = [];
  const attendanceGroups = new Map();
  attendanceRequests.forEach((request) => {
    const key = `${request.source.category}\u0000${request.source.spreadsheetId}`;
    if (!attendanceGroups.has(key)) {
      attendanceGroups.set(key, { source: request.source, requests: [] });
    }
    attendanceGroups.get(key).requests.push(request);
  });
  const attendanceBatches = [...attendanceGroups.values()].flatMap((group) => {
    const batches = [];
    for (let index = 0; index < group.requests.length; index += 8) {
      batches.push({
        source: group.source,
        requests: group.requests.slice(index, index + 8),
        kind: "attendanceBatch",
      });
    }
    return batches;
  });
  const mfrGroups = new Map();
  tardinessRequests.forEach((request) => {
    const requestWithKind = { ...request, kind: "tardiness" };
    const key = `${request.source.category}\u0000${request.source.spreadsheetId}`;
    if (!mfrGroups.has(key)) {
      mfrGroups.set(key, { source: request.source, requests: [] });
    }
    mfrGroups.get(key).requests.push(requestWithKind);
  });
  const mfrValueBatches = [...mfrGroups.values()].flatMap((group) => {
    const batches = [];
    for (let index = 0; index < group.requests.length; index += 8) {
      batches.push({
        source: group.source,
        requests: group.requests.slice(index, index + 8),
        kind: "mfrValuesBatch",
      });
    }
    return batches;
  });
  const totalTabRequests = attendanceRequests.length +
    tardinessRequests.length;
  setMfrLoadingProgress(0, totalTabRequests, true);
  const sourceRequests = [...attendanceBatches, ...mfrValueBatches];
  try {
    let completedRequests = 0;
    const resultGroups = [];
    const requestBatchSize = 4;
    for (
      let startIndex = 0;
      startIndex < sourceRequests.length;
      startIndex += requestBatchSize
    ) {
      const requestBatch = sourceRequests.slice(
        startIndex,
        startIndex + requestBatchSize,
      );
      const batchResults = await Promise.all(requestBatch.map(async (request) => {
        const { source, sheetName, kind } = request;
        const requestCount = kind === "attendanceBatch" ||
            kind === "mfrValuesBatch"
          ? request.requests.length
          : 1;
        let timeoutId;
        try {
          const payload = await Promise.race([
            kind === "attendanceBatch"
              ? api("attendanceValuesBatch", {
                category: source.category,
                spreadsheetId: source.spreadsheetId,
                sheetNames: request.requests.map((item) => item.sheetName),
              })
              : kind === "mfrValuesBatch"
              ? loadMfrValuesBatch(source, request.requests)
              : api("values", {
                category: source.category,
                spreadsheetId: source.spreadsheetId,
                sheetName,
              }),
            new Promise((resolve, reject) => {
              timeoutId = setTimeout(
                () => reject(new Error("The sheet request timed out after 90 seconds.")),
                90_000,
              );
            }),
          ]);
          if (kind === "attendanceBatch") {
            return request.requests.map((item) => {
              try {
                const sheetPayload = payload?.sheets?.[item.sheetName];
                if (!sheetPayload) {
                  throw new Error(
                    payload?.errors?.[item.sheetName] ||
                      `The batch response did not include "${item.sheetName}".`,
                  );
                }
                return {
                  ...item,
                  kind: "attendance",
                  data: parseMfrAttendanceSheet(
                    item.source,
                    item.sheetName,
                    sheetPayload,
                  ),
                };
              } catch (error) {
                return {
                  ...item,
                  kind: "attendance",
                  error,
                  errorMessage: error instanceof Error
                    ? error.message
                    : String(error),
                };
              }
            });
          }
          if (kind === "mfrValuesBatch") {
            return request.requests.map((item) => {
              try {
                const sheetPayload = payload?.sheets?.[item.sheetName];
                if (!sheetPayload) {
                  throw new Error(
                    payload?.errors?.[item.sheetName] ||
                      `The batch response did not include "${item.sheetName}".`,
                  );
                }
                const data = parseMfrTardinessSheet(
                  item.sheetName,
                  sheetPayload,
                );
                return { ...item, data };
              } catch (error) {
                return {
                  ...item,
                  error,
                  errorMessage: error instanceof Error
                    ? error.message
                    : String(error),
                };
              }
            });
          }
          const data = parseMfrAttendanceSheet(source, sheetName, payload);
          return [{ ...request, data }];
        } catch (error) {
          const errorMessage = error instanceof Error
            ? error.message
            : String(error);
          return kind === "attendanceBatch" || kind === "mfrValuesBatch"
            ? request.requests.map((item) => ({
                ...item,
                ...(kind === "attendanceBatch" ? { kind: "attendance" } : {}),
                error,
                errorMessage,
              }))
            : [{ ...request, error, errorMessage }];
        } finally {
          clearTimeout(timeoutId);
          completedRequests += requestCount;
          if (loadToken === state.mfrLoadToken) {
            setMfrLoadingProgress(
              completedRequests,
              totalTabRequests,
              true,
            );
          }
        }
      }));
      resultGroups.push(...batchResults);
    }
    const results = resultGroups.flat();
    if (loadToken !== state.mfrLoadToken) return;

    results.forEach((result) => {
      if (result.error) {
        loadErrors.push({
          sourceName: `${result.source.spreadsheetName || result.source.spreadsheetId} (${result.kind.toUpperCase()})`,
          sheetName: result.sheetName,
          message: (result.errorMessage || "No error message returned.").slice(0, 500),
        });
        console.error(
          `MFR ${result.kind} tab "${result.sheetName}" in "${result.source.spreadsheetName || result.source.spreadsheetId}" failed to load:`,
          result.error,
        );
        return;
      }
      if (result.kind === "attendance") {
        loadedSheets.push(result.data);
        return;
      }
      result.data.forEach((dayTotals, date) => {
        const totals = tardinessByDate.get(date) || {
          manpowerLate: 0,
          minutesLate: 0,
        };
        totals.manpowerLate += dayTotals.manpowerLate;
        totals.minutesLate += dayTotals.minutesLate;
        tardinessByDate.set(date, totals);
      });
      loadedTardinessSheets += 1;
    });

    state.mfrAttendanceSheets = loadedSheets;
    state.mfrTardinessByDate = tardinessByDate;
    state.mfrTardinessSourceCount = loadedTardinessSheets;
    const rosterSheets = loadedSheets.filter((sheet) => sheet.kind === "roster");
    const requestedRosterSheetCount = attendanceRequests.filter(
      ({ sheetName }) => {
        const normalizedName = normalizeHeader(sheetName);
        return !normalizedName.includes("crosstraining") &&
          !normalizedName.includes("reliever");
      },
    ).length;
    const uniqueEmployeeCodes = new Set();
    rosterSheets.forEach((sheet) => {
      sheet.rows.forEach((employee) => {
        const employeeKey = getMfrEmployeeCodeKey(employee);
        if (employeeKey) uniqueEmployeeCodes.add(employeeKey);
      });
    });
    state.mfrRequiredTotal = uniqueEmployeeCodes.size;
    state.mfrRequiredLoaded = requestedRosterSheetCount > 0 &&
      rosterSheets.length === requestedRosterSheetCount;
    updateMfrWeeklyHeadcount();
    state.mfrAvailableDates = [...new Set(
      loadedSheets.flatMap((sheet) => sheet.dates),
    )].sort();
    const updateMfrLoadSummary = () => {
      setMfrNotice(
        state.mfrAvailableDates.length
          ? ""
          : "No Attendance dates were found.",
        loadErrors,
      );
    };
    populateMfrDateRangeOptions();
    updateMfrLoadSummary();
    renderMfrReport();
  } catch (error) {
    if (loadToken !== state.mfrLoadToken) return;
    setMfrNotice(error.message || "Could not load Attendance data.");
    console.error("MFR attendance load failed:", error);
  } finally {
    if (loadToken === state.mfrLoadToken) {
      setMfrLoadingProgress(
        totalTabRequests || 1,
        totalTabRequests || 1,
        true,
      );
      state.mfrLoading = false;
      els.mfrFromDateFilter.disabled = !state.mfrAvailableDates.length;
      els.mfrToDateFilter.disabled = !state.mfrAvailableDates.length;
      els.mfrRefreshButton.disabled = false;
    }
  }
}

function updateMfrWeeklyHeadcount() {
  els.mfrWeeklyHeadcount.textContent = state.mfrRequiredLoaded
    ? String(state.mfrRequiredTotal)
    : "—";
}

function getMfrEmployeeKey(employee) {
  const code = String(employee.empCode ?? "").trim().toUpperCase();
  const name = String(employee.name ?? "").trim().toUpperCase();
  return code ? `CODE:${code}` : name ? `NAME:${name}` : "";
}

function getMfrEmployeeCodeKey(employee) {
  const code = String(employee.empCode ?? "").trim().toUpperCase();
  return code ? `CODE:${code}` : "";
}

function setMfrReportSlide(index) {
  const activeSlide = Math.max(0, Math.min(1, Number(index) || 0));
  const isWeekly = activeSlide === 0;
  state.mfrReportSlide = activeSlide;
  els.mfrReportCarouselTrack.style.transform =
    `translateX(-${activeSlide * 100}%)`;
  els.mfrWeeklyReportPanel.setAttribute("aria-hidden", String(!isWeekly));
  els.mfrMonthlyReportPanel.setAttribute("aria-hidden", String(isWeekly));
  els.mfrWeeklyReportPanel.inert = !isWeekly;
  els.mfrMonthlyReportPanel.inert = isWeekly;
  els.mfrReportPreviousButton.disabled = isWeekly;
  els.mfrReportNextButton.disabled = !isWeekly;
  els.mfrReportSlideIndicator.textContent = isWeekly
    ? "WEEKLY REPORT (1 OF 2)"
    : "MONTHLY WEEKDAY SUMMARY (2 OF 2)";
}

async function loadMfrWeeklyDashboard(forceRefresh = false) {
  const loadToken = ++state.mfrWeeklyLoadToken;
  els.mfrWeeklyNotice.textContent = "";
  els.mfrWeeklyMonthFilter.replaceChildren(
    new Option("LOADING MONTHS...", ""),
  );
  els.mfrWeeklyWeekFilter.replaceChildren(
    new Option("SELECT A MONTH FIRST", ""),
  );
  els.mfrWeeklyMonthFilter.disabled = true;
  els.mfrWeeklyWeekFilter.disabled = true;
  els.mfrWeeklyRefreshButton.disabled = true;
  els.mfrWeeklyBody.replaceChildren();
  els.mfrMonthlyBody.replaceChildren();

  try {
    if (
      forceRefresh ||
      !state.mfrAttendanceSheets.length ||
      !state.mfrAvailableDates.length
    ) {
      await loadMfrAttendanceData();
    }
    if (
      loadToken !== state.mfrWeeklyLoadToken ||
      dashboardKey(state.activeDashboard) !== "mfr dashboard"
    ) return;

    populateMfrWeeklyMonthOptions();
    if (!state.mfrAvailableDates.length) {
      els.mfrWeeklyNotice.textContent = els.mfrNotice.textContent ||
        "NO ATTENDANCE DATES FOUND.";
    } else {
      els.mfrWeeklyNotice.textContent = els.mfrNotice.textContent;
    }
    renderMfrWeeklyReport();
    renderMfrMonthlyReport();
  } catch (error) {
    if (loadToken !== state.mfrWeeklyLoadToken) return;
    els.mfrWeeklyNotice.textContent = (
      error.message || "COULD NOT LOAD MFR ATTENDANCE DATA."
    ).toUpperCase();
    console.error("MFR weekly attendance load failed:", error);
  } finally {
    if (loadToken === state.mfrWeeklyLoadToken) {
      els.mfrWeeklyMonthFilter.disabled = !state.mfrAvailableDates.length;
      els.mfrWeeklyWeekFilter.disabled =
        !state.mfrAvailableDates.length ||
        els.mfrWeeklyWeekFilter.options.length <= 1;
      els.mfrWeeklyRefreshButton.disabled = false;
    }
  }
}

function populateMfrWeeklyMonthOptions() {
  const previousMonth = els.mfrWeeklyMonthFilter.value;
  const currentMonth = getMfrCurrentMonth();
  const months = [...new Set([
    ...state.mfrAvailableDates.map((date) => date.slice(0, 7)),
    currentMonth,
  ])].sort();
  els.mfrWeeklyMonthFilter.replaceChildren(
    new Option(months.length ? "SELECT MONTH" : "NO MONTHS AVAILABLE", ""),
  );
  months.forEach((month) => {
    const [year, monthNumber] = month.split("-").map(Number);
    els.mfrWeeklyMonthFilter.appendChild(new Option(
      `${DASHBOARD_MONTH_NAMES[monthNumber - 1]} ${year}`.toUpperCase(),
      month,
    ));
  });
  els.mfrWeeklyMonthFilter.value = months.includes(previousMonth)
    ? previousMonth
    : currentMonth;
  updateMfrWeeklyWeekOptions();
}

function mfrDateToIso(date) {
  return `${date.getUTCFullYear()}-${String(date.getUTCMonth() + 1).padStart(2, "0")}-${String(date.getUTCDate()).padStart(2, "0")}`;
}

function getMfrCurrentMonth() {
  const now = new Date();
  return `${now.getFullYear()}-${String(now.getMonth() + 1).padStart(2, "0")}`;
}

function getMfrCurrentWeekStart() {
  const now = new Date();
  const monday = new Date(Date.UTC(
    now.getFullYear(),
    now.getMonth(),
    now.getDate(),
  ));
  monday.setUTCDate(monday.getUTCDate() - ((monday.getUTCDay() + 6) % 7));
  return mfrDateToIso(monday);
}

function getMfrIsoWeekNumber(date) {
  const thursday = new Date(Date.UTC(
    date.getUTCFullYear(),
    date.getUTCMonth(),
    date.getUTCDate(),
  ));
  const weekdayOffset = (thursday.getUTCDay() + 6) % 7;
  thursday.setUTCDate(thursday.getUTCDate() - weekdayOffset + 3);
  const firstThursday = new Date(Date.UTC(thursday.getUTCFullYear(), 0, 4));
  const firstWeekdayOffset = (firstThursday.getUTCDay() + 6) % 7;
  firstThursday.setUTCDate(firstThursday.getUTCDate() - firstWeekdayOffset + 3);
  return 1 + Math.round(
    (thursday.getTime() - firstThursday.getTime()) / (7 * 86_400_000),
  );
}

function getMfrMonthWeeks(month) {
  const [year, monthNumber] = month.split("-").map(Number);
  if (!year || !monthNumber) return [];
  const firstDay = new Date(Date.UTC(year, monthNumber - 1, 1));
  const lastDay = new Date(Date.UTC(year, monthNumber, 0));
  const firstMonday = new Date(firstDay);
  firstMonday.setUTCDate(
    firstDay.getUTCDate() - ((firstDay.getUTCDay() + 6) % 7),
  );
  const weeks = [];
  for (
    const monday = new Date(firstMonday);
    monday <= lastDay;
    monday.setUTCDate(monday.getUTCDate() + 7)
  ) {
    const sunday = new Date(monday);
    sunday.setUTCDate(sunday.getUTCDate() + 6);
    const startDate = mfrDateToIso(monday);
    const endDate = mfrDateToIso(sunday);
    const hasMonthDate = state.mfrAvailableDates.some((date) =>
      date.slice(0, 7) === month && date >= startDate && date <= endDate
    );
    if (hasMonthDate) {
      weeks.push({
        startDate,
        endDate,
        weekNumber: getMfrIsoWeekNumber(monday),
      });
    }
  }
  const currentWeekStart = getMfrCurrentWeekStart();
  if (
    month === getMfrCurrentMonth() &&
    !weeks.some((week) => week.startDate === currentWeekStart)
  ) {
    const monday = new Date(`${currentWeekStart}T00:00:00Z`);
    const sunday = new Date(monday);
    sunday.setUTCDate(sunday.getUTCDate() + 6);
    weeks.push({
      startDate: currentWeekStart,
      endDate: mfrDateToIso(sunday),
      weekNumber: getMfrIsoWeekNumber(monday),
    });
  }
  return weeks.sort((first, second) =>
    first.startDate.localeCompare(second.startDate)
  );
}

function updateMfrWeeklyWeekOptions() {
  const month = els.mfrWeeklyMonthFilter.value;
  const previousWeek = els.mfrWeeklyWeekFilter.value;
  const weeks = getMfrMonthWeeks(month);
  els.mfrWeeklyWeekFilter.replaceChildren(
    new Option(weeks.length ? "SELECT WEEK" : "NO WEEKS AVAILABLE", ""),
  );
  weeks.forEach((week) => {
    const startDate = parseDashboardDate(week.startDate, week.startDate);
    const endDate = parseDashboardDate(week.endDate, week.endDate);
    const dateLabel = (date) => {
      if (!date) return "";
      return `${date.getUTCDate()}-${DASHBOARD_MONTH_NAMES[date.getUTCMonth()]}`.toUpperCase();
    };
    els.mfrWeeklyWeekFilter.appendChild(new Option(
      `WEEK ${week.weekNumber}: ${dateLabel(startDate)} TO ${dateLabel(endDate)}`,
      week.startDate,
    ));
  });
  const currentWeekStart = month === getMfrCurrentMonth()
    ? getMfrCurrentWeekStart()
    : "";
  const defaultWeek = weeks.some((week) =>
    week.startDate === currentWeekStart
  )
    ? currentWeekStart
    : weeks[weeks.length - 1]?.startDate || "";
  els.mfrWeeklyWeekFilter.value = weeks.some((week) =>
    week.startDate === previousWeek
  )
    ? previousWeek
    : defaultWeek;
  els.mfrWeeklyWeekFilter.disabled = !weeks.length || state.mfrLoading;
}

function getMfrAttendanceDayTotals(date) {
  const relieverEmployees = new Set();
  const crossTraineeEmployees = new Set();
  const absentEmployees = new Set();
  const presentEmployees = new Set();
  state.mfrAttendanceSheets.forEach((sheet) => {
    if (!sheet.dates.includes(date)) return;
    sheet.rows.forEach((employee) => {
      const attendance = employee.byDate.get(date);
      const employeeKey = getMfrEmployeeCodeKey(employee);
      if (!employeeKey) return;
      if (sheet.kind === "reliever" && attendance?.status === "√") {
        relieverEmployees.add(employeeKey);
      }
      if (sheet.kind === "cross" && attendance?.status === "√") {
        crossTraineeEmployees.add(employeeKey);
      }
      if (attendance?.status === "√") presentEmployees.add(employeeKey);
      if (attendance?.status === "AB") absentEmployees.add(employeeKey);
    });
  });
  const tardinessTotals = state.mfrTardinessByDate.get(date);
  const dateOfWeek = new Date(`${date}T00:00:00Z`).getUTCDay();
  const useAttendanceShiftRequirement = dateOfWeek === 0 || dateOfWeek === 6 ||
    Boolean(getPhilippineHoliday(date));
  const attendanceShiftHeadcount = useAttendanceShiftRequirement
    ? getMfrAttendanceShiftHeadcount(date)
    : 0;
  const required = !state.mfrRequiredLoaded
    ? 0
    : useAttendanceShiftRequirement
    ? attendanceShiftHeadcount
    : state.mfrRequiredTotal;
  const regularPost = getMfrAttendanceRegularPostHeadcount(date);
  return {
    required,
    regularPost,
    regularPostAvailable: hasMfrAttendanceSource("roster", date),
    reliever: relieverEmployees.size,
    relieverAvailable: hasMfrAttendanceSource("reliever", date),
    crossTrainee: crossTraineeEmployees.size,
    crossTraineeAvailable: hasMfrAttendanceSource("cross", date),
    absent: absentEmployees.size,
    present: presentEmployees.size,
    manpowerLate: tardinessTotals?.manpowerLate || 0,
    minutesLate: tardinessTotals?.minutesLate || 0,
  };
}

function getMfrAttendanceRegularPostHeadcount(date) {
  const employees = new Set();
  state.mfrAttendanceSheets.forEach((sheet) => {
    if (
      sheet.kind !== "roster" ||
      !sheet.aStatDates.includes(date)
    ) return;
    sheet.rows.forEach((employee) => {
      if (employee.byDate.get(date)?.status !== "√") return;
      const employeeKey = getMfrEmployeeKey(employee);
      if (employeeKey) employees.add(employeeKey);
    });
  });
  return employees.size;
}

function hasMfrAttendanceSource(kind, date = "") {
  return state.mfrAttendanceSheets.some((sheet) => {
    if (sheet.kind !== kind) return false;
    return sheet.aStatDates.length > 0 &&
      (!date || sheet.aStatDates.includes(date));
  });
}

function getMfrAttendanceShiftHeadcount(date) {
  const employees = new Set();
  state.mfrAttendanceSheets.forEach((sheet) => {
    if (sheet.kind !== "roster") return;
    sheet.rows.forEach((employee) => {
      const attendance = employee.byDate.get(date);
      const shift = normalizeMfrShift(attendance?.shift || employee.shift);
      if (!shift) return;
      const employeeKey = getMfrEmployeeCodeKey(employee);
      if (employeeKey) employees.add(employeeKey);
    });
  });
  return employees.size;
}

function renderMfrWeeklyReport() {
  const weekStart = els.mfrWeeklyWeekFilter.value;
  const week = getMfrMonthWeeks(els.mfrWeeklyMonthFilter.value)
    .find((entry) => entry.startDate === weekStart);
  const headRows = [];
  const makeHeaderCell = (row, label, rowSpan = 1) => {
    const cell = document.createElement("th");
    cell.scope = "col";
    cell.textContent = label;
    if (rowSpan > 1) cell.rowSpan = rowSpan;
    row.appendChild(cell);
  };
  const firstHeaderRow = document.createElement("tr");
  const secondHeaderRow = document.createElement("tr");
  const dates = [];
  if (week) {
    const monday = parseDashboardDate(week.startDate, week.startDate);
    for (let offset = 0; offset < 7; offset += 1) {
      const date = new Date(monday);
      date.setUTCDate(monday.getUTCDate() + offset);
      dates.push(mfrDateToIso(date));
    }
  }
  makeHeaderCell(
    firstHeaderRow,
    week ? `WEEK ${week.weekNumber}` : "WEEK",
    2,
  );
  const dayNames = [
    "MONDAY",
    "TUESDAY",
    "WEDNESDAY",
    "THURSDAY",
    "FRIDAY",
    "SATURDAY",
    "SUNDAY",
  ];
  dates.forEach((date, index) => {
    const day = parseDashboardDate(date, date);
    makeHeaderCell(firstHeaderRow, dayNames[index]);
    makeHeaderCell(
      secondHeaderRow,
      `${day.getUTCDate()}-${DASHBOARD_MONTH_NAMES[day.getUTCMonth()]}`.toUpperCase(),
    );
  });
  ["SUMMARY", "TARGET", "TOTAL", "TOTAL AVERAGE"].forEach((label) =>
    makeHeaderCell(firstHeaderRow, label, 2)
  );
  headRows.push(firstHeaderRow, secondHeaderRow);
  els.mfrWeeklyHead.replaceChildren(...headRows);
  els.mfrWeeklyBody.replaceChildren();
  els.mfrWeeklyTitle.textContent = week
    ? `WEEK ${week.weekNumber}: ${
      formatDashboardDate(parseDashboardDate(week.startDate, week.startDate))
    } TO ${
      formatDashboardDate(parseDashboardDate(week.endDate, week.endDate))
    }`
    : "SELECT MONTH AND WEEK";
  if (!week) {
    const row = document.createElement("tr");
    const cell = document.createElement("td");
    cell.colSpan = 12;
    cell.textContent = "NO ATTENDANCE WEEK AVAILABLE.";
    row.appendChild(cell);
    els.mfrWeeklyBody.appendChild(row);
    return;
  }

  const hasRegularPostSource = hasMfrAttendanceSource("roster");
  const hasRelieverSource = hasMfrAttendanceSource("reliever");
  const hasCrossTraineeSource = hasMfrAttendanceSource("cross");
  const dailyTotals = dates.map((date) => getMfrAttendanceDayTotals(date));
  const weekTotal = dailyTotals.reduce((total, day) => {
    total.required += day.required;
    total.regularPost += day.regularPost;
    total.reliever += day.reliever;
    total.crossTrainee += day.crossTrainee;
    total.absent += day.absent;
    total.present += day.present;
    total.manpowerLate += day.manpowerLate;
    total.minutesLate += day.minutesLate;
    return total;
  }, {
    required: 0,
    regularPost: 0,
    reliever: 0,
    crossTrainee: 0,
    absent: 0,
    present: 0,
    manpowerLate: 0,
    minutesLate: 0,
  });
  const percentage = (numerator, denominator) =>
    denominator ? `${(numerator / denominator * 100).toFixed(2)}%` : "—";
  const metrics = [
    {
      key: "required",
      label: "TOTAL REQUIRED",
      target: "",
      dailyValue: (day) => state.mfrRequiredLoaded
        ? day.required
        : "—",
      total: state.mfrRequiredLoaded ? weekTotal.required : "—",
      average: state.mfrRequiredLoaded && hasRegularPostSource
        ? percentage(weekTotal.regularPost, weekTotal.required)
        : "—",
      averageRowSpan: 2,
    },
    {
      key: "regularPost",
      label: "TOTAL REG. POST",
      target: "",
      omitAverageCell: true,
      dailyValue: (day) => day.regularPostAvailable ? day.regularPost : "—",
      total: hasRegularPostSource ? weekTotal.regularPost : "—",
    },
    {
      key: "reliever",
      label: "TOTAL RELIEVER",
      target: "",
      dailyValue: (day) => day.relieverAvailable ? day.reliever : "—",
      total: hasRelieverSource ? weekTotal.reliever : "—",
      average: hasRelieverSource && hasRegularPostSource
        ? percentage(weekTotal.reliever, weekTotal.regularPost)
        : "—",
    },
    {
      key: "crossTrainee",
      label: "TOTAL CROSSTRAINEE",
      target: "",
      dailyValue: (day) =>
        day.crossTraineeAvailable ? day.crossTrainee : "—",
      total: hasCrossTraineeSource ? weekTotal.crossTrainee : "—",
      average: hasCrossTraineeSource
        ? percentage(weekTotal.crossTrainee, weekTotal.required)
        : "—",
    },
    {
      key: "attendanceAverage",
      label: "ATTENDANCE AVERAGE",
      summaryLabel: "TOTAL AVERAGE W/ RELIEVER",
      target: "95%",
      dailyValue: (day) => hasRegularPostSource && hasRelieverSource
        ? percentage(day.regularPost + day.reliever, day.required)
        : "—",
      total: hasRegularPostSource && hasRelieverSource
        ? percentage(
          weekTotal.regularPost + weekTotal.reliever,
          weekTotal.required,
        )
        : "—",
      average: "",
    },
    {
      key: "manpowerLate",
      label: "TOTAL MANPOWER LATE",
      target: "",
      dailyValue: (day) => state.mfrTardinessSourceCount
        ? day.manpowerLate
        : "—",
      total: state.mfrTardinessSourceCount ? weekTotal.manpowerLate : "—",
    },
    {
      key: "minutesLate",
      label: "TOTAL MINUTES OF LATE",
      target: "",
      dailyValue: (day) => state.mfrTardinessSourceCount
        ? day.minutesLate
        : "—",
      total: state.mfrTardinessSourceCount ? weekTotal.minutesLate : "—",
    },
    {
      key: "tardinessAverage",
      label: "TARDINESS AVERAGE",
      summaryLabel: "TOTAL AVERAGE",
      target: "1.5%",
      dailyValue: (day) => state.mfrTardinessSourceCount
        ? percentage(day.manpowerLate, day.regularPost)
        : "—",
      total: state.mfrTardinessSourceCount
        ? percentage(weekTotal.manpowerLate, weekTotal.regularPost)
        : "—",
    },
    {
      key: "absent",
      label: "TOTAL # OF ABSENCE",
      target: "",
      total: weekTotal.absent,
    },
    {
      key: "present",
      label: "TOTAL # OF PRESENT",
      target: "",
      total: weekTotal.present,
    },
    {
      key: "absenteeismAverage",
      label: "ABSENTEEISM AVERAGE",
      summaryLabel: "TOTAL AVERAGE",
      target: "5%",
      dailyValue: (day) => percentage(day.absent, day.present),
      total: percentage(weekTotal.absent, weekTotal.required),
      average: "",
    },
  ];
  metrics.forEach((metric) => {
    const row = document.createElement("tr");
    row.dataset.mfrMetric = metric.key;
    const labelCell = document.createElement("th");
    labelCell.scope = "row";
    labelCell.textContent = metric.label;
    row.appendChild(labelCell);
    dailyTotals.forEach((day) => {
      const cell = document.createElement("td");
      const value = metric.dailyValue
        ? metric.dailyValue(day)
        : Object.prototype.hasOwnProperty.call(day, metric.key)
          ? day[metric.key]
          : "—";
      cell.textContent = String(value).toUpperCase();
      row.appendChild(cell);
    });
    [
      metric.summaryLabel || metric.label,
      metric.target,
      metric.total,
    ].forEach((value) => {
      const cell = document.createElement("td");
      cell.textContent = String(value ?? "").toUpperCase();
      row.appendChild(cell);
    });
    if (!metric.omitAverageCell) {
      const averageCell = document.createElement("td");
      if (metric.averageRowSpan) {
        averageCell.rowSpan = metric.averageRowSpan;
      }
      averageCell.textContent = String(metric.average ?? "").toUpperCase();
      row.appendChild(averageCell);
    }
    els.mfrWeeklyBody.appendChild(row);
  });
}

function getMfrMonthWeekdayTotals(month) {
  const createTotals = () => ({
    required: 0,
    regularPost: 0,
    reliever: 0,
    crossTrainee: 0,
    absent: 0,
    present: 0,
    manpowerLate: 0,
    minutesLate: 0,
  });
  const metricKeys = [
    "required",
    "regularPost",
    "reliever",
    "crossTrainee",
    "absent",
    "present",
    "manpowerLate",
    "minutesLate",
  ];
  const weekdays = Array.from({ length: 7 }, createTotals);
  const [year, monthNumber] = month.split("-").map(Number);
  const daysInMonth = new Date(Date.UTC(year, monthNumber, 0)).getUTCDate();
  for (let dayNumber = 1; dayNumber <= daysInMonth; dayNumber += 1) {
    const date = mfrDateToIso(
      new Date(Date.UTC(year, monthNumber - 1, dayNumber)),
    );
    const weekdayIndex = (parseDashboardDate(date, date).getUTCDay() + 6) % 7;
    const dayTotals = getMfrAttendanceDayTotals(date);
    metricKeys.forEach((key) => {
      weekdays[weekdayIndex][key] += dayTotals[key];
    });
  }

  const total = createTotals();
  weekdays.forEach((weekday) => {
    metricKeys.forEach((key) => {
      total[key] += weekday[key];
    });
  });
  return { weekdays, total };
}

function renderMfrMonthlyReport() {
  const month = els.mfrWeeklyMonthFilter.value;
  const monthParts = month.split("-").map(Number);
  const monthName = monthParts[1]
    ? DASHBOARD_MONTH_NAMES[monthParts[1] - 1]
    : "";
  const year = monthParts[0] || "";
  const dayNames = [
    "MONDAY",
    "TUESDAY",
    "WEDNESDAY",
    "THURSDAY",
    "FRIDAY",
    "SATURDAY",
    "SUNDAY",
  ];
  const firstHeaderRow = document.createElement("tr");
  const secondHeaderRow = document.createElement("tr");
  const addHeaderCell = (row, label) => {
    const cell = document.createElement("th");
    cell.scope = "col";
    cell.textContent = label;
    row.appendChild(cell);
  };
  addHeaderCell(firstHeaderRow, "");
  addHeaderCell(firstHeaderRow, "");
  dayNames.forEach((dayName) => addHeaderCell(firstHeaderRow, dayName));
  ["SUMMARY", "TARGET %", "TOTAL", "TOTAL AVERAGE"].forEach((label) =>
    addHeaderCell(firstHeaderRow, label)
  );
  addHeaderCell(secondHeaderRow, monthName ? `${monthName} ${year}` : "");
  addHeaderCell(secondHeaderRow, "");
  dayNames.forEach(() => addHeaderCell(secondHeaderRow, monthName));
  ["", "", "", ""].forEach((label) =>
    addHeaderCell(secondHeaderRow, label)
  );
  els.mfrMonthlyHead.replaceChildren(firstHeaderRow, secondHeaderRow);
  els.mfrMonthlyBody.replaceChildren();
  els.mfrMonthlyTitle.textContent = monthName
    ? `MONTHLY WEEKDAY SUMMARY: ${monthName} ${year}`
    : "SELECT A MONTH";
  if (!monthName) {
    const row = document.createElement("tr");
    const cell = document.createElement("td");
    cell.colSpan = 13;
    cell.textContent = "NO MONTHLY ATTENDANCE DATA AVAILABLE.";
    row.appendChild(cell);
    els.mfrMonthlyBody.appendChild(row);
    return;
  }

  const hasRegularPostSource = hasMfrAttendanceSource("roster");
  const hasRelieverSource = hasMfrAttendanceSource("reliever");
  const hasCrossTraineeSource = hasMfrAttendanceSource("cross");
  const { weekdays, total } = getMfrMonthWeekdayTotals(month);
  const percentage = (numerator, denominator) =>
    denominator ? `${(numerator / denominator * 100).toFixed(2)}%` : "—";
  const metrics = [
    {
      key: "required",
      label: "TOTAL REQUIRED",
      target: "",
      dailyValue: (day) => state.mfrRequiredLoaded
        ? day.required
        : "—",
      total: state.mfrRequiredLoaded ? total.required : "—",
      average: state.mfrRequiredLoaded && hasRegularPostSource
        ? percentage(total.regularPost, total.required)
        : "—",
      averageRowSpan: 2,
    },
    {
      key: "regularPost",
      label: "TOTAL REG. POST",
      target: "",
      omitAverageCell: true,
      dailyValue: (day) => day.regularPostAvailable ? day.regularPost : "—",
      total: hasRegularPostSource ? total.regularPost : "—",
    },
    {
      key: "reliever",
      label: "TOTAL RELIEVER",
      target: "",
      dailyValue: (day) => day.relieverAvailable ? day.reliever : "—",
      total: hasRelieverSource ? total.reliever : "—",
      average: hasRelieverSource && hasRegularPostSource
        ? percentage(total.reliever, total.regularPost)
        : "—",
    },
    {
      key: "crossTrainee",
      label: "TOTAL CROSSTRAINEE",
      target: "",
      dailyValue: (day) =>
        day.crossTraineeAvailable ? day.crossTrainee : "—",
      total: hasCrossTraineeSource ? total.crossTrainee : "—",
      average: hasCrossTraineeSource
        ? percentage(total.crossTrainee, total.required)
        : "—",
    },
    {
      key: "attendanceAverage",
      label: "ATTENDANCE AVERAGE",
      target: "95%",
      dailyValue: (day) => hasRegularPostSource && hasRelieverSource
        ? percentage(day.regularPost + day.reliever, day.required)
        : "—",
      total: hasRegularPostSource && hasRelieverSource
        ? percentage(
          total.regularPost + total.reliever,
          total.required,
        )
        : "—",
      average: "",
    },
    {
      key: "manpowerLate",
      label: "TOTAL MANPOWER LATE",
      target: "",
      total: state.mfrTardinessSourceCount ? total.manpowerLate : "—",
      dailyValue: (day) => state.mfrTardinessSourceCount
        ? day.manpowerLate
        : "—",
    },
    {
      key: "minutesLate",
      label: "TOTAL MINUTES OF LATE",
      target: "",
      total: state.mfrTardinessSourceCount ? total.minutesLate : "—",
      dailyValue: (day) => state.mfrTardinessSourceCount
        ? day.minutesLate
        : "—",
    },
    {
      key: "tardinessAverage",
      label: "TARDINESS AVERAGE",
      target: "1.5%",
      total: state.mfrTardinessSourceCount
        ? percentage(total.manpowerLate, total.regularPost)
        : "—",
      dailyValue: (day) => state.mfrTardinessSourceCount
        ? percentage(day.manpowerLate, day.regularPost)
        : "—",
    },
    {
      key: "absent",
      label: "TOTAL # OF ABSENCE",
      target: "",
      total: total.absent,
    },
    {
      key: "present",
      label: "TOTAL # OF PRESENT",
      target: "",
      total: total.present,
    },
    {
      key: "absenteeismAverage",
      label: "ABSENTEEISM AVERAGE",
      target: "5%",
      dailyValue: (day) => percentage(day.absent, day.present),
      total: percentage(total.absent, total.required),
      average: "",
    },
  ];
  metrics.forEach((metric) => {
    const row = document.createElement("tr");
    row.dataset.mfrMetric = metric.key;
    [monthName, metric.label].forEach((label, index) => {
      const cell = document.createElement(index ? "th" : "td");
      if (index) cell.scope = "row";
      cell.textContent = label;
      row.appendChild(cell);
    });
    weekdays.forEach((day) => {
      const cell = document.createElement("td");
      const value = metric.dailyValue
        ? metric.dailyValue(day)
        : Object.prototype.hasOwnProperty.call(day, metric.key)
          ? day[metric.key]
          : "—";
      cell.textContent = String(value).toUpperCase();
      row.appendChild(cell);
    });
    [
      metric.label,
      metric.target,
      metric.total,
    ].forEach((value) => {
      const cell = document.createElement("td");
      cell.textContent = String(value ?? "").toUpperCase();
      row.appendChild(cell);
    });
    if (!metric.omitAverageCell) {
      const averageCell = document.createElement("td");
      if (metric.averageRowSpan) {
        averageCell.rowSpan = metric.averageRowSpan;
      }
      averageCell.textContent = String(metric.average ?? "").toUpperCase();
      row.appendChild(averageCell);
    }
    els.mfrMonthlyBody.appendChild(row);
  });
}

function setMfrLoadingProgress(completed, total, visible) {
  const percent = total > 0
    ? Math.max(0, Math.min(100, Math.round(completed / total * 100)))
    : visible
    ? 0
    : 100;
  [
    [
      els.mfrLoadingProgress,
      els.mfrLoadingProgressBar,
      els.mfrLoadingProgressPercent,
    ],
    [
      els.mfrWeeklyLoadingProgress,
      els.mfrWeeklyLoadingProgressBar,
      els.mfrWeeklyLoadingProgressPercent,
    ],
  ].forEach(([container, bar, label]) => {
    container.classList.toggle("hidden", !visible);
    container.setAttribute("aria-valuenow", String(percent));
    bar.style.width = `${percent}%`;
    label.textContent = `${percent}%`;
  });
}

function setMfrNotice(message, errors = []) {
  els.mfrNotice.textContent = String(message ?? "").toUpperCase();
  els.mfrLoadErrorsPanel.open = errors.length > 0;
  els.mfrLoadErrorsList.replaceChildren();
  errors.forEach(({ sourceName, sheetName, message: errorMessage }) => {
    const item = document.createElement("li");
    item.textContent =
      `${sourceName} / ${sheetName}: ${errorMessage}`;
    els.mfrLoadErrorsList.appendChild(item);
  });
  els.mfrLoadErrorsSummary.textContent =
    `FAILED MFR SOURCE TABS (${errors.length})`;
  els.mfrLoadErrorsPanel.classList.toggle("hidden", !errors.length);
}

function populateMfrDateRangeOptions() {
  const dates = state.mfrAvailableDates;
  const firstDate = dates[0] || "";
  const latestDate = dates[dates.length - 1] || "";
  const isAvailableRangeDate = (date) =>
    Boolean(date && firstDate && date >= firstDate && date <= latestDate);
  const previousFromDate = els.mfrFromDateFilter.value;
  const previousToDate = els.mfrToDateFilter.value;
  let fromDate = isAvailableRangeDate(previousFromDate)
    ? previousFromDate
    : latestDate;
  let toDate = isAvailableRangeDate(previousToDate)
    ? previousToDate
    : latestDate;
  if (fromDate && toDate && fromDate > toDate) {
    fromDate = latestDate;
    toDate = latestDate;
  }

  els.mfrFromDateFilter.min = firstDate;
  els.mfrFromDateFilter.max = latestDate;
  els.mfrToDateFilter.min = firstDate;
  els.mfrToDateFilter.max = latestDate;
  els.mfrFromDateFilter.value = fromDate;
  els.mfrToDateFilter.value = toDate;
  syncFormattedDatePicker(els.mfrFromDateFilter);
  syncFormattedDatePicker(els.mfrToDateFilter);
  els.mfrFromDateFilter.disabled = !dates.length || state.mfrLoading;
  els.mfrToDateFilter.disabled = !dates.length || state.mfrLoading;
}

function renderMfrReport() {
  const fromDate = els.mfrFromDateFilter.value;
  const toDate = els.mfrToDateFilter.value;
  const hasValidRange = Boolean(fromDate && toDate && fromDate <= toDate);
  const selectedDates = hasValidRange
    ? state.mfrAvailableDates.filter((date) =>
      date >= fromDate && date <= toDate
    )
    : [];
  const formatDate = (date) => {
    const parsedDate = parseDashboardDate(date, date);
    return parsedDate ? formatDashboardDate(parsedDate) : date;
  };
  const dateRangeLabel = hasValidRange
    ? fromDate === toDate
      ? formatDate(fromDate)
      : `FROM ${formatDate(fromDate)} TO ${formatDate(toDate)}`
    : fromDate && toDate
      ? "INVALID DATE RANGE"
      : "";
  els.mfrDailyTitle.textContent = dateRangeLabel
    ? `DAILY MANNING ATTENDANCE - ${dateRangeLabel}`
    : "DAILY MANNING ATTENDANCE";
  els.mfrShiftSummaryTitle.textContent = dateRangeLabel
    ? `MANNING BY SHIFT - ${dateRangeLabel}`
    : "MANNING BY SHIFT";
  const { rows, total, shifts } = getMfrDailyAttendanceSummary(selectedDates);
  els.mfrOverallRequirement.textContent = String(total.requirement);
  els.mfrOverallActual.textContent = String(total.actual);
  els.mfrOverallAverage.textContent = total.requirement
    ? `${(total.actual / total.requirement * 100).toFixed(2)}%`
    : "0%";
  renderMfrDailyAttendanceTable(rows, total, hasValidRange);
  renderMfrShiftSummaryTable(shifts, hasValidRange);
  render3dPieChart(
    els.mfrSummaryChart,
    els.mfrSummaryChartLegend,
    [
      { label: "MANNING PRESENT", value: total.actual },
      { label: "RELIEVER", value: total.reliever },
      { label: "CROSS TRAINEE", value: total.crossTrainee },
      { label: "ABSENT", value: total.absent },
    ],
    new Map([
      ["MANNING PRESENT", "#86efac"],
      ["RELIEVER", "#60a5fa"],
      ["CROSS TRAINEE", "#fbbf24"],
      ["ABSENT", "#ef4444"],
    ]),
    "NO ATTENDANCE DATA FOR THIS DATE RANGE",
    `Three-dimensional Daily Manning attendance chart for ${dateRangeLabel || "the selected date range"}`,
  );
}

function getMfrDailyAttendanceSummary(dates) {
  const aggregates = new Map();
  const areaOrder = new Map();
  const getAggregate = (areaValue, shiftValue) => {
    const area = String(areaValue || "").trim() || "UNASSIGNED AREA";
    const areaKey = normalizeHeader(area);
    const shift = shiftValue;
    const key = `${areaKey}\u0000${shift}`;
    if (!areaOrder.has(areaKey)) areaOrder.set(areaKey, areaOrder.size);
    if (!aggregates.has(key)) {
      aggregates.set(key, {
        area,
        areaOrder: areaOrder.get(areaKey),
        shift,
        requirement: 0,
        totalManpower: 0,
        actual: 0,
        absent: 0,
        vacancy: 0,
        reliever: 0,
        crossTrainee: 0,
        coordinatorRequirement: 0,
        coordinatorActual: 0,
      });
    }
    return aggregates.get(key);
  };

  if (!Array.isArray(dates) || !dates.length) {
    return {
      rows: [],
      total: {
        requirement: 0,
        totalManpower: 0,
        actual: 0,
        absent: 0,
        vacancy: 0,
        reliever: 0,
        crossTrainee: 0,
        coordinatorRequirement: 0,
        coordinatorActual: 0,
      },
      shifts: [],
    };
  }

  dates.forEach((date) => {
    state.mfrAttendanceSheets.forEach((sheet) => {
      sheet.rows.forEach((employee) => {
        const attendance = employee.byDate.get(date);
        if (sheet.kind === "roster") {
          const shift = normalizeMfrShift(attendance?.shift || employee.shift);
          if (!shift) return;
          if (["RDOD", "NS", "NON OPS"].includes(attendance?.status)) return;
          const aggregate = getAggregate(employee.area, shift);
          aggregate.requirement += 1;
          const isCoordinator = normalizeHeader(employee.position).includes("coor");
          if (isCoordinator) aggregate.coordinatorRequirement += 1;
          if (attendance?.status === "√") {
            aggregate.actual += 1;
            if (isCoordinator) aggregate.coordinatorActual += 1;
          } else if (attendance?.status === "AB") {
            aggregate.absent += 1;
          }
          return;
        }

        if (attendance?.status !== "√") return;
        const shift = normalizeMfrShift(attendance.shift || employee.shift);
        if (!shift) return;
        const area = attendance.area || employee.area;
        const aggregate = getAggregate(area, shift);
        if (sheet.kind === "reliever") aggregate.reliever += 1;
        else aggregate.crossTrainee += 1;
      });
    });
  });

  const shiftOrder = (shift) => shift === "AM" ? 0 : 1;
  const rows = [...aggregates.values()].sort((first, second) =>
    first.areaOrder - second.areaOrder ||
    shiftOrder(first.shift) - shiftOrder(second.shift)
  );
  rows.forEach((row) => {
    row.vacancy = Math.max(
      0,
      row.requirement - row.actual - row.absent,
    );
    row.totalManpower = row.actual + row.absent;
  });

  const createTotals = () => ({
    requirement: 0,
    totalManpower: 0,
    actual: 0,
    absent: 0,
    vacancy: 0,
    reliever: 0,
    crossTrainee: 0,
    coordinatorRequirement: 0,
    coordinatorActual: 0,
  });
  const total = rows.reduce((result, row) => {
    Object.keys(result).forEach((key) => {
      result[key] += row[key] || 0;
    });
    return result;
  }, createTotals());
  const shifts = ["AM", "PM"].map((shift) => {
    const shiftTotal = rows
      .filter((row) => row.shift === shift)
      .reduce((result, row) => {
        Object.keys(result).forEach((key) => {
          result[key] += row[key] || 0;
        });
        return result;
      }, createTotals());
    return { shift, ...shiftTotal };
  });
  return { rows, total, shifts };
}

function renderMfrDailyAttendanceTable(rows, total, hasDate) {
  const columns = [
    "AREA",
    "SHIFT",
    "TOTAL REQ.",
    "TOTAL MANPOWER",
    "ACTUAL",
    "RELIEVER",
    "SHIFT %",
    "COOR %",
    "CROSS TRAINEE",
    "VACANCY",
    "ABSENT",
  ];
  const header = document.createElement("tr");
  columns.forEach((label) => {
    const cell = document.createElement("th");
    cell.scope = "col";
    cell.textContent = label;
    header.appendChild(cell);
  });
  els.mfrDailyHead.replaceChildren(header);
  els.mfrDailyBody.replaceChildren();
  const appendCell = (row, value, isHeader = false, rowSpan = 1) => {
    const cell = document.createElement(isHeader ? "th" : "td");
    cell.textContent = String(value).toUpperCase();
    if (rowSpan > 1) cell.rowSpan = rowSpan;
    row.appendChild(cell);
  };
  const formatPercent = (numerator, denominator) =>
    denominator ? `${(numerator / denominator * 100).toFixed(2)}%` : "0.00%";
  if (!hasDate || !rows.length) {
    const row = document.createElement("tr");
    const cell = document.createElement("td");
    cell.colSpan = columns.length;
    cell.textContent = hasDate
      ? "NO ATTENDANCE ROWS FOUND FOR THIS DATE RANGE."
      : "SELECT A VALID FROM/TO DATE RANGE.";
    row.appendChild(cell);
    els.mfrDailyBody.appendChild(row);
    return;
  }

  const areaGroups = new Map();
  rows.forEach((entry) => {
    const key = normalizeHeader(entry.area);
    if (!areaGroups.has(key)) {
      areaGroups.set(key, { area: entry.area, rows: [] });
    }
    areaGroups.get(key).rows.push(entry);
  });
  const emptyShift = (shift) => ({
    shift,
    requirement: 0,
    actual: 0,
    absent: 0,
    vacancy: 0,
    reliever: 0,
    crossTrainee: 0,
    coordinatorRequirement: 0,
    coordinatorActual: 0,
    totalManpower: 0,
  });
  areaGroups.forEach((group) => {
    ["AM", "PM"].forEach((shift, index) => {
      const entry = group.rows.find((row) => row.shift === shift) ||
        emptyShift(shift);
      const row = document.createElement("tr");
      if (index === 0) appendCell(row, group.area, true, 2);
      appendCell(row, shift);
      appendCell(row, entry.requirement);
      appendCell(row, entry.totalManpower);
      appendCell(row, entry.actual);
      appendCell(row, entry.reliever);
      appendCell(row, formatPercent(entry.actual, entry.requirement));
      appendCell(row, entry.coordinatorRequirement
        ? formatPercent(
          entry.coordinatorActual,
          entry.coordinatorRequirement,
        )
        : "—");
      appendCell(row, entry.crossTrainee);
      appendCell(row, entry.vacancy);
      appendCell(row, entry.absent);
      els.mfrDailyBody.appendChild(row);
    });
  });

  const totalRow = document.createElement("tr");
  totalRow.className = "mfr-total-row";
  appendCell(totalRow, "TOTAL", true);
  appendCell(totalRow, "");
  appendCell(totalRow, total.requirement);
  appendCell(totalRow, total.totalManpower);
  appendCell(totalRow, total.actual);
  appendCell(totalRow, total.reliever);
  appendCell(totalRow, formatPercent(total.actual, total.requirement));
  appendCell(totalRow, total.coordinatorRequirement
    ? formatPercent(
      total.coordinatorActual,
      total.coordinatorRequirement,
    )
    : "—");
  appendCell(totalRow, total.crossTrainee);
  appendCell(totalRow, total.vacancy);
  appendCell(totalRow, total.absent);
  els.mfrDailyBody.appendChild(totalRow);
}

function renderMfrShiftSummaryTable(shifts, hasDate) {
  const columns = [
    "SHIFT",
    "REQUIREMENT",
    "TOTAL ACTUAL MANNING",
    "TOTAL VACANCY",
    "TOTAL ABSENT",
    "TOTAL RELIEVER",
    "AVERAGE %",
    "TOTAL CROSS TRAINEE",
  ];
  const header = document.createElement("tr");
  columns.forEach((label) => {
    const cell = document.createElement("th");
    cell.scope = "col";
    cell.textContent = label;
    header.appendChild(cell);
  });
  els.mfrShiftSummaryHead.replaceChildren(header);
  els.mfrShiftSummaryBody.replaceChildren();
  if (!hasDate || !shifts.length) {
    const row = document.createElement("tr");
    const cell = document.createElement("td");
    cell.colSpan = columns.length;
    cell.textContent = hasDate
      ? "NO ATTENDANCE ROWS FOUND FOR THIS DATE RANGE."
      : "SELECT A VALID FROM/TO DATE RANGE.";
    row.appendChild(cell);
    els.mfrShiftSummaryBody.appendChild(row);
    return;
  }
  shifts.forEach((entry) => {
    const row = document.createElement("tr");
    [
      entry.shift,
      entry.requirement,
      entry.actual,
      entry.vacancy,
      entry.absent,
      entry.reliever,
      entry.requirement
        ? `${(entry.actual / entry.requirement * 100).toFixed(2)}%`
        : "0.00%",
      entry.crossTrainee,
    ].forEach((value) => {
      const cell = document.createElement("td");
      cell.textContent = String(value).toUpperCase();
      row.appendChild(cell);
    });
    els.mfrShiftSummaryBody.appendChild(row);
  });
}

function renderAttendanceSummaryCounts(counts, canReconcile = false) {
  const fragment = document.createDocumentFragment();
  ATTENDANCE_SUMMARY_ROWS.forEach(({ label }) => {
    const count = counts.get(label) || 0;
    const row = document.createElement("tr");
    const statusCell = document.createElement("th");
    statusCell.scope = "row";
    statusCell.textContent = label;
    const countCell = document.createElement("td");
    countCell.textContent = String(count);
    row.append(statusCell, countCell);
    fragment.appendChild(row);
  });
  els.attendanceSummaryBody.replaceChildren(fragment);
  const total = ATTENDANCE_SUMMARY_ROWS
    .filter(({ status }) => status)
    .reduce((sum, { label }) => sum + (counts.get(label) || 0), 0);
  els.attendanceSummaryTotal.textContent = String(total);
  if (!canReconcile) {
    els.attendanceSummaryDifference.textContent = "—";
    return;
  }

  const present = counts.get("TOTAL PRESENT") || 0;
  const rosterTotal = (counts.get("AM") || 0) + (counts.get("PM") || 0);
  const otherStatuses = ATTENDANCE_SUMMARY_ROWS
    .filter(({ status }) => status && status !== "√")
    .reduce((sum, { label }) => sum + (counts.get(label) || 0), 0);
  els.attendanceSummaryDifference.textContent = String(
    present - (rosterTotal - otherStatuses),
  );
}

function getAttendanceSummaryDateColumns(shiftIndex) {
  if (!isAttendanceGroupedDateSheet()) {
    return getAttendanceDateColumns().map((column) => ({
      ...column,
      shiftIndex,
    }));
  }
  return getAttendanceDateGroups()
    .map((group) => {
      const statusColumn = group.columns.find((column) =>
        column.field === "astat"
      );
      if (!statusColumn) return null;
      const dateShiftColumn = group.columns.find((column) =>
        column.field === "shift"
      );
      return {
        date: group.date,
        index: statusColumn.index,
        shiftIndex: dateShiftColumn?.index ?? shiftIndex,
      };
    })
    .filter((column) => column !== null)
    .sort((first, second) => first.date - second.date);
}

function countAttendanceSummaryRows(
  rows,
  dateColumns,
  fromDate,
  toDate,
  shiftIndex,
  employeeIndexes,
) {
  const counts = new Map(ATTENDANCE_SUMMARY_ROWS.map(({ label }) => [label, 0]));
  const matchingDateColumns = dateColumns.filter(({ date }) =>
    (!fromDate || date >= fromDate) && (!toDate || date <= toDate)
  ).sort((first, second) => first.date - second.date);
  const recognizedStatuses = new Set(
    REPORT_STATUS_LEGEND.map(({ code }) =>
      code.replace(/\s+/g, " ").trim().toUpperCase()
    ),
  );
  const dailyTotalsByStatus = new Map(
    ATTENDANCE_SUMMARY_ROWS.filter(({ status }) => status).map(
      ({ label, status }) => [status, label],
    ),
  );

  const dailyCounts = matchingDateColumns.map((dateColumn) => {
    const dateCounts = new Map(
      ATTENDANCE_SUMMARY_ROWS.map(({ label }) => [label, 0]),
    );
    rows.forEach((row) => {
      const hasEmployee = employeeIndexes.some((index) =>
        String(row[index] ?? "").trim()
      );
      if (!hasEmployee) return;
      const rowShiftIndex = dateColumn.shiftIndex ?? shiftIndex;
      const shift = rowShiftIndex >= 0
        ? String(row[rowShiftIndex] ?? "").trim().toUpperCase()
        : "";
      if (dateCounts.has(shift)) {
        dateCounts.set(shift, dateCounts.get(shift) + 1);
      }
      const rawStatus = String(row[dateColumn.index] ?? "")
        .trim()
        .replace(/\s+/g, " ")
        .toUpperCase();
      const status = rawStatus === "✓" ? "√" : rawStatus;
      if (!recognizedStatuses.has(status)) return;
      const dailyTotal = dailyTotalsByStatus.get(status);
      if (dailyTotal) {
        dateCounts.set(dailyTotal, dateCounts.get(dailyTotal) + 1);
      }
    });
    dateCounts.forEach((count, label) => {
      counts.set(label, counts.get(label) + count);
    });
    return { date: dateColumn.date, counts: dateCounts };
  });
  return {
    counts,
    matchingDateColumnCount: matchingDateColumns.length,
    dailyCounts,
  };
}

function renderAttendanceSummaryChart(dailyCounts) {
  const statusRows = ATTENDANCE_SUMMARY_ROWS.filter(({ status }) => status);
  const colors = [
    "#86efac",
    "#dc2626",
    "#d97706",
    "#7c3aed",
    "#059669",
    "#0891b2",
    "#db2777",
    "#4f46e5",
    "#65a30d",
    "#475569",
  ];
  const colorByStatus = new Map(
    statusRows.map(({ label }, index) => [label, colors[index % colors.length]]),
  );
  const totalsByStatus = new Map(statusRows.map(({ label }) => [label, 0]));
  dailyCounts.forEach(({ counts }) => {
    statusRows.forEach(({ label }) => {
      totalsByStatus.set(
        label,
        totalsByStatus.get(label) + (counts.get(label) || 0),
      );
    });
  });
  const slices = statusRows
    .map(({ label }) => ({ label, value: totalsByStatus.get(label) }))
    .filter(({ value }) => value > 0);
  const total = slices.reduce((sum, { value }) => sum + value, 0);
  const rosterTotal = dailyCounts.reduce(
    (sum, { counts }) =>
      sum + (counts.get("AM") || 0) + (counts.get("PM") || 0),
    0,
  );
  const mfrCount = [
    "TOTAL PRESENT",
    "DAILY TOTAL NON OPS",
    "DAILY TOTAL RDOD",
  ].reduce((sum, label) => sum + (totalsByStatus.get(label) || 0), 0);
  const mfrPercentage = rosterTotal
    ? `${((mfrCount / rosterTotal) * 100).toFixed(2)}%`
    : "—";
  els.attendanceSummaryMfr.textContent =
    `TOTAL AVERAGE MFR - ${mfrPercentage}`;
  render3dPieChart(
    els.attendanceSummaryChart,
    els.attendanceSummaryChartLegend,
    slices,
    colorByStatus,
    "NO ATTENDANCE DATA FOR THIS DATE RANGE",
    `Three-dimensional pie chart of attendance statuses, total ${total}`,
  );
}

function render3dPieChart(
  chart,
  legend,
  slices,
  colorByLabel,
  emptyMessage,
  ariaLabel,
  formatHoverLabel = (label, value, percentage) =>
    `${label} ${value} (${percentage}%)`,
  showPercentages = true,
  highlightLabel = "",
) {
  chart.replaceChildren();
  legend.replaceChildren();
  const validSlices = slices.filter(({ value }) =>
    Number.isFinite(value) && value > 0
  );
  const total = validSlices.reduce((sum, { value }) => sum + value, 0);
  const svgNamespace = "http://www.w3.org/2000/svg";
  const createSvgElement = (name, attributes, text) => {
    const element = document.createElementNS(svgNamespace, name);
    Object.entries(attributes).forEach(([key, value]) => {
      element.setAttribute(key, String(value));
    });
    if (text !== undefined) element.textContent = text;
    return element;
  };
  const shadeColor = (color, amount) => {
    const channels = color.slice(1).match(/.{2}/g) || [];
    return `#${channels.map((channel) =>
      Math.max(0, parseInt(channel, 16) - amount)
        .toString(16)
        .padStart(2, "0")
    ).join("")}`;
  };
  validSlices.forEach(({ label, value }) => {
    const item = document.createElement("li");
    if (highlightLabel) {
      item.classList.add(
        label === highlightLabel ? "is-selected" : "is-muted",
      );
    }
    const color = colorByLabel.get(label) || "#94a3b8";
    const percentage = Math.round((value / total) * 100);
    item.style.borderLeftColor = color;
    item.style.borderLeftWidth = "3px";
    const swatch = document.createElement("span");
    swatch.style.backgroundColor = color;
    const statusLabel = document.createElement("span");
    statusLabel.className = "attendance-summary-chart-legend-label";
    statusLabel.textContent = label;
    const statusCount = document.createElement("strong");
    statusCount.textContent = showPercentages
      ? `${value} · ${percentage}%`
      : `${value} HC`;
    statusCount.title = showPercentages
      ? `${value} (${percentage}%)`
      : `${value} headcount`;
    item.append(
      swatch,
      statusLabel,
      statusCount,
    );
    legend.appendChild(item);
  });
  if (!validSlices.length) {
    chart.setAttribute("viewBox", "0 0 520 360");
    chart.setAttribute("width", "520");
    chart.setAttribute("height", "360");
    chart.setAttribute("aria-label", emptyMessage);
    chart.appendChild(createSvgElement("text", {
      x: 260,
      y: 180,
      "text-anchor": "middle",
      class: "attendance-summary-chart-empty",
    }, emptyMessage));
    return;
  }

  const width = 520;
  const height = 360;
  const centerX = 260;
  const centerY = 155;
  const radiusX = 208;
  const radiusY = 132;
  const depth = 34;
  const pointAt = (angle, verticalOffset = 0) => {
    const radians = (angle * Math.PI) / 180;
    return {
    x: centerX + radiusX * Math.cos(radians),
    y: centerY + radiusY * Math.sin(radians) + verticalOffset,
    };
  };
  chart.setAttribute("viewBox", `0 0 ${width} ${height}`);
  chart.setAttribute("width", String(width));
  chart.setAttribute("height", String(height));
  chart.setAttribute("preserveAspectRatio", "xMidYMid meet");
  chart.setAttribute("aria-label", ariaLabel);

  const arcPath = (startAngle, endAngle, offset = 0) => {
    const start = pointAt(startAngle, offset);
    const end = pointAt(endAngle, offset);
    const largeArc = endAngle - startAngle > 180 ? 1 : 0;
    return {
    start,
    end,
    largeArc,
    path: `M ${start.x} ${start.y} A ${radiusX} ${radiusY} 0 ${largeArc} 1 ${end.x} ${end.y}`,
    };
  };
  const segments = [];
  let angle = -90;
  validSlices.forEach((slice) => {
    const endAngle = angle + (slice.value / total) * 360;
    segments.push({ ...slice, startAngle: angle, endAngle });
    angle = endAngle;
  });

  const sliceGroups = segments.map((segment) => {
    const percentage = Math.round((segment.value / total) * 100);
    const classes = ["attendance-summary-pie-slice"];
    if (highlightLabel) {
      classes.push(
        segment.label === highlightLabel ? "is-selected" : "is-muted",
      );
    }
    return {
      ...segment,
      group: createSvgElement("g", {
        class: classes.join(" "),
        tabindex: "0",
        focusable: "true",
        role: "img",
        "aria-label": showPercentages
          ? `${segment.label}: ${segment.value} (${percentage}%)`
          : `${segment.label}: ${segment.value} headcount`,
      }),
    };
  });
  const calloutsBySlice = new Map();
  sliceGroups.forEach(({ startAngle, endAngle, label, value, group }) => {
    const frontStart = Math.max(startAngle, 0);
    const frontEnd = Math.min(endAngle, 180);
    if (frontEnd <= frontStart) return;
    const side = arcPath(frontStart, frontEnd, depth);
    const top = arcPath(frontStart, frontEnd);
    const color = colorByLabel.get(label);
    const sideSlice = createSvgElement("path", {
      d: `M ${top.start.x} ${top.start.y} L ${side.start.x} ${side.start.y} ${side.path.slice(side.path.indexOf("A"))} L ${top.end.x} ${top.end.y} Z`,
      fill: shadeColor(color, 35),
      stroke: shadeColor(color, 45),
    });
    sideSlice.appendChild(createSvgElement("title", {}, `${label}: ${value}`));
    group.appendChild(sideSlice);
  });

  if (sliceGroups.length === 1) {
    const { label, value, group } = sliceGroups[0];
    const color = colorByLabel.get(label);
    const slice = createSvgElement("path", {
      d: `M ${centerX - radiusX} ${centerY} A ${radiusX} ${radiusY} 0 1 0 ${centerX + radiusX} ${centerY} A ${radiusX} ${radiusY} 0 1 0 ${centerX - radiusX} ${centerY} Z`,
      fill: color,
      stroke: "#ffffff",
      "stroke-width": 1.5,
    });
    slice.appendChild(createSvgElement(
      "title",
      {},
      `${label}: ${value}`,
    ));
    group.appendChild(slice);
  } else {
    sliceGroups.forEach(({ startAngle, endAngle, label, value, group }) => {
      const start = pointAt(startAngle);
      const end = pointAt(endAngle);
      const largeArc = endAngle - startAngle > 180 ? 1 : 0;
      const slice = createSvgElement("path", {
        d: `M ${centerX} ${centerY} L ${start.x} ${start.y} A ${radiusX} ${radiusY} 0 ${largeArc} 1 ${end.x} ${end.y} Z`,
        fill: colorByLabel.get(label),
        stroke: "#ffffff",
        "stroke-width": 1.5,
      });
      slice.appendChild(createSvgElement("title", {}, `${label}: ${value}`));
      group.appendChild(slice);
    });
  }

  sliceGroups.forEach(({ label, value, startAngle, endAngle, group }) => {
    const percentage = Math.round((value / total) * 100);
    const middleAngle = (startAngle + endAngle) / 2;
    const radians = (middleAngle * Math.PI) / 180;
    if (percentage >= 8) {
      const labelPoint = {
        x: centerX + radiusX * 0.62 * Math.cos(radians),
        y: centerY + radiusY * 0.62 * Math.sin(radians),
      };
      group.appendChild(createSvgElement("text", {
        x: labelPoint.x,
        y: labelPoint.y,
        "text-anchor": "middle",
        "dominant-baseline": "middle",
        class: "attendance-summary-pie-label",
      }, showPercentages ? `${percentage}%` : String(value)));
    }

    const anchor = pointAt(middleAngle);
    const horizontal = Math.abs(Math.cos(radians)) >=
      Math.abs(Math.sin(radians));
    const side = horizontal
      ? Math.cos(radians) >= 0 ? "right" : "left"
      : Math.sin(radians) >= 0 ? "bottom" : "top";
    const labelY = Math.max(46, Math.min(height - 54, anchor.y));
    const textAnchor = side === "right"
      ? "end"
      : side === "left"
      ? "start"
      : anchor.x < width * 0.35
      ? "start"
      : anchor.x > width * 0.65
      ? "end"
      : "middle";
    const endPoint = {
      x: side === "right" || textAnchor === "end"
        ? width - 32
        : side === "left" || textAnchor === "start"
        ? 32
        : centerX,
      y: side === "bottom"
        ? height - 54
        : side === "top"
        ? 46
        : labelY,
    };
    const callout = createSvgElement("g", {
      class: "attendance-summary-pie-callout",
      "aria-hidden": "true",
    });
    callout.appendChild(createSvgElement("path", {
      d: `M ${anchor.x} ${anchor.y} L ${endPoint.x} ${endPoint.y}`,
      stroke: colorByLabel.get(label) || "#64748b",
    }));
    callout.appendChild(createSvgElement("circle", {
      cx: anchor.x,
      cy: anchor.y,
      r: 4,
      fill: colorByLabel.get(label) || "#64748b",
    }));
    const calloutLabel = showPercentages
      ? formatHoverLabel(label, value, percentage)
      : `${label}: ${value} HC`;
    const calloutFontSize = chart.closest(".manning-summary-pie-chart")
      ? 30
      : 19;
    const calloutBoxWidth = Math.min(
      width - 20,
      calloutLabel.length * calloutFontSize * 0.56 + 24,
    );
    const calloutBoxHeight = calloutFontSize + 12;
    const calloutBoxX = textAnchor === "start"
      ? endPoint.x - 8
      : textAnchor === "end"
      ? endPoint.x - calloutBoxWidth + 8
      : endPoint.x - calloutBoxWidth / 2;
    callout.appendChild(createSvgElement("rect", {
      x: Math.max(10, Math.min(width - calloutBoxWidth - 10, calloutBoxX)),
      y: endPoint.y - calloutBoxHeight / 2,
      width: calloutBoxWidth,
      height: calloutBoxHeight,
      rx: 9,
      fill: "rgba(15, 35, 60, .96)",
      stroke: "#ffffff",
      "stroke-width": 1.5,
    }));
    callout.appendChild(createSvgElement("text", {
      x: endPoint.x,
      y: endPoint.y,
      "text-anchor": textAnchor,
      "dominant-baseline": "middle",
    }, calloutLabel));
    calloutsBySlice.set(group, callout);
  });
  sliceGroups.forEach(({ group, startAngle, endAngle }) => {
    if (sliceGroups.length > 1) {
      const middleAngle = ((startAngle + endAngle) / 2) * Math.PI / 180;
      const liftDistance = 20;
      group.style.setProperty(
        "--attendance-summary-pie-lift-x",
        `${Math.cos(middleAngle) * liftDistance}px`,
      );
      group.style.setProperty(
        "--attendance-summary-pie-lift-y",
        `${Math.sin(middleAngle) * liftDistance}px`,
      );
    }
    chart.appendChild(group);
  });
  let hoveredSlice = null;
  let focusedSlice = null;
  calloutsBySlice.forEach((callout) => chart.appendChild(callout));
  const updateActiveCallout = () => {
    const activeSlice = hoveredSlice || focusedSlice;
    calloutsBySlice.forEach((callout, group) => {
      const active = group === activeSlice;
      callout.classList.toggle("is-active", active);
      callout.setAttribute("aria-hidden", String(!active));
    });
  };
  sliceGroups.forEach(({ group }) => {
    group.addEventListener("pointerenter", () => {
      hoveredSlice = group;
      updateActiveCallout();
    });
    group.addEventListener("pointerleave", () => {
      if (hoveredSlice === group) hoveredSlice = null;
      updateActiveCallout();
    });
    group.addEventListener("focus", () => {
      focusedSlice = group;
      updateActiveCallout();
    });
    group.addEventListener("blur", () => {
      if (focusedSlice === group) focusedSlice = null;
      updateActiveCallout();
    });
  });
}

function initializeAttendanceSummaryDateRange() {
  if (state.attendanceSummaryRangeInitialized) return;
  state.attendanceSummaryRangeInitialized = true;
  if (
    els.attendanceSummaryFromDate.value ||
    els.attendanceSummaryToDate.value
  ) {
    return;
  }
  els.attendanceSummaryFromDate.value = els.attendanceFromDate.value;
  els.attendanceSummaryToDate.value = els.attendanceToDate.value;
  syncFormattedDatePicker(els.attendanceSummaryFromDate);
  syncFormattedDatePicker(els.attendanceSummaryToDate);
}

function loadAttendanceSummary() {
  state.isAttendanceSummaryLoading = true;
  els.attendanceSummaryButton.disabled = true;
  els.attendanceSummaryNotice.textContent = "";
  els.attendanceSummaryNotice.hidden = true;
  renderAttendanceSummaryChart([]);
  renderAttendanceSummaryCounts(
    new Map(ATTENDANCE_SUMMARY_ROWS.map(({ label }) => [label, 0])),
  );

  try {
    const fromDate = parseDashboardDate(
      els.attendanceSummaryFromDate.value,
      els.attendanceSummaryFromDate.value,
    );
    const toDate = parseDashboardDate(
      els.attendanceSummaryToDate.value,
      els.attendanceSummaryToDate.value,
    );
    let rangeLabel = "all available dates";
    if (fromDate || toDate) {
      rangeLabel = `${fromDate ? formatDashboardDate(fromDate) : "EARLIEST"} TO ${
        toDate ? formatDashboardDate(toDate) : "LATEST"
      }`;
    }

    if (fromDate && toDate && fromDate > toDate) {
      els.attendanceSummaryNotice.textContent =
        "The From date must be on or before the To date.";
      els.attendanceSummaryNotice.hidden = false;
      return;
    }

    const mappedColumns = getMappedColumns(ATTENDANCE_MASTERLIST_COLUMNS);
    const shiftIndex = mappedColumns.find((column) =>
      column.label === "SHIFT"
    )?.index ?? -1;
    const employeeCodeIndex = mappedColumns.find((column) =>
      column.label === "EMPCODE"
    )?.index ?? -1;
    const fullNameIndex = mappedColumns.find((column) =>
      column.label === "FULL NAME"
    )?.index ?? -1;
    const employeeIndexes = [employeeCodeIndex, fullNameIndex]
      .filter((index, position, indexes) =>
        index >= 0 && indexes.indexOf(index) === position
      );
    const summaryDateColumns = getAttendanceSummaryDateColumns(shiftIndex);
    const {
      counts,
      matchingDateColumnCount,
      dailyCounts,
    } = countAttendanceSummaryRows(
      state.rows,
      summaryDateColumns,
      fromDate,
      toDate,
      shiftIndex,
      employeeIndexes,
    );
    const hasShiftColumn = shiftIndex >= 0 ||
      summaryDateColumns.some(({ shiftIndex: index }) => index >= 0);
    renderAttendanceSummaryChart(dailyCounts);
    const canReconcile = Boolean(
      matchingDateColumnCount &&
        hasShiftColumn &&
        employeeIndexes.length,
    );
    renderAttendanceSummaryCounts(counts, canReconcile);
    const activeSource = getActiveSource();
    const sourceLabel = [
      activeSource?.spreadsheetName,
      state.sheetName,
    ].filter(Boolean).join(" / ") || "the selected Attendance sheet";
    if (!matchingDateColumnCount) {
      els.attendanceSummaryNotice.textContent =
        `No attendance date columns found for ${rangeLabel} on ${sourceLabel}.`;
      els.attendanceSummaryNotice.hidden = false;
    } else if (!hasShiftColumn || !employeeIndexes.length) {
      els.attendanceSummaryNotice.textContent =
        "SHIFT or employee column not found; AM/PM counts are zero.";
      els.attendanceSummaryNotice.hidden = false;
    }
  } finally {
    state.isAttendanceSummaryLoading = false;
    els.attendanceSummaryButton.disabled =
      !state.sources.some((source) =>
        dashboardKey(source.category) === "attendance"
      );
    applyPendingAppUpdate();
  }
}

function updateAttendanceDateDefaults() {
  if (!isAttendanceDashboard()) return;
  if (els.attendanceFromDate.value && els.attendanceToDate.value) return;
  const today = new Date();
  let fromDate = new Date(Date.UTC(
    today.getFullYear(),
    today.getMonth(),
    today.getDate(),
  ));
  let toDate = new Date(fromDate);
  toDate.setUTCDate(toDate.getUTCDate() + 6);
  const sortedDates = [...new Set(
    getAttendanceDateColumns().map(({ date }) => date.getTime()),
  )].map((time) => new Date(time)).sort((first, second) => first - second);
  const hasAvailableDatesInRange = sortedDates.some((date) =>
    date >= fromDate && date <= toDate
  );
  if (sortedDates.length && !hasAvailableDatesInRange) {
    fromDate = sortedDates.find((date) => date >= fromDate) ||
      sortedDates[sortedDates.length - 1];
    toDate = new Date(fromDate);
    toDate.setUTCDate(toDate.getUTCDate() + 6);
  }
  const formatInputDate = (date) => {
    const pad = (part) => String(part).padStart(2, "0");
    return `${date.getUTCFullYear()}-${pad(date.getUTCMonth() + 1)}-${pad(date.getUTCDate())}`;
  };
  els.attendanceFromDate.value = formatInputDate(fromDate);
  els.attendanceToDate.value = formatInputDate(toDate);
  syncFormattedDatePicker(els.attendanceFromDate);
  syncFormattedDatePicker(els.attendanceToDate);
}

function getSilColumns() {
  const columns = getMappedColumns(SIL_SUMMARY_COLUMNS);
  const rateColumn = columns.find((column) => column.label === "RATE");
  if (!rateColumn || rateColumn.index < 0) return columns;
  return [
    ...columns,
    { label: "AMOUNT", index: rateColumn.index, calculation: "sil-amount" }
  ];
}

function calculateSilAmount(value, rawValue) {
  const amount = getSilAmountValue(value, rawValue);
  if (amount === null) return "";
  return new Intl.NumberFormat("en-US", {
    minimumFractionDigits: 2,
    maximumFractionDigits: 2
  }).format(amount);
}

function getSilAmountValue(value, rawValue) {
  const rate = getSilRateValue(value, rawValue);
  return rate === null ? null : rate * 5;
}

function getSilRateValue(value, rawValue) {
  const rateValue = typeof rawValue === "number"
    ? rawValue
    : String(value ?? "").replace(/,/g, "").trim();
  if (rateValue === "") return null;
  const rate = typeof rateValue === "number" ? rateValue : Number(rateValue);
  return Number.isFinite(rate) ? rate : null;
}

function getSilReportFileName() {
  const month = els.silMonthSelect.value
    ? `-${els.silMonthSelect.selectedOptions[0].textContent}`
    : "";
  const year = els.silYearSelect.value ? `-${els.silYearSelect.value}` : "";
  return `SIL-Report${month}${year}`;
}

function printSilReport() {
  if (!isSilMasterlistSheet()) return;
  const originalTitle = document.title;
  document.title = getSilReportFileName();
  try {
    window.print();
  } finally {
    document.title = originalTitle;
  }
}

function downloadSilExcel() {
  if (!isSilMasterlistSheet()) return;
  const columns = getVisibleColumns().filter((column) => column.index >= 0);
  const rows = filteredRows();
  const xmlEscape = (value) => String(value ?? "")
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;")
    .replace(/'/g, "&apos;");
  const cell = (value, type = "String") =>
    `<Cell><Data ss:Type="${type}">${xmlEscape(value)}</Data></Cell>`;
  const reportPeriod = [
    "SIL REPORT",
    `Month: ${els.silMonthSelect.selectedOptions[0].textContent}`,
    `Year: ${els.silYearSelect.value || "All years"}`,
    `Total Amount: ${els.silTotalAmount.textContent}`
  ].join(" | ");
  const xmlRows = [
    `<Row><Cell ss:MergeAcross="${Math.max(columns.length - 1, 0)}"><Data ss:Type="String">${xmlEscape(reportPeriod)}</Data></Cell></Row>`,
    `<Row>${columns.map((column) => cell(column.label)).join("")}</Row>`,
    ...rows.map((row) => {
      const rowIndex = getStateRowIndex(row);
      const rawRow = state.rawRows[state.rowNumbers[rowIndex] - 1] || [];
      return `<Row>${columns.map((column) => {
        if (column.calculation === "sil-amount") {
          const amount = getSilAmountValue(row[column.index], rawRow[column.index]);
          return amount === null ? cell("") : cell(amount, "Number");
        }
        if (column.label === "RATE") {
          const rate = getSilRateValue(row[column.index], rawRow[column.index]);
          return rate === null
            ? cell(formatDashboardCell(row[column.index], rawRow[column.index], state.headers[column.index]))
            : cell(rate, "Number");
        }
        return cell(formatDashboardCell(
          row[column.index],
          rawRow[column.index],
          state.headers[column.index],
        ));
      }).join("")}</Row>`;
    }),
    `<Row>${columns.map((column, index) => {
      if (column.calculation === "sil-amount") {
        return cell(calculateSilReportTotal(rows), "Number");
      }
      return cell(index === 0 ? "TOTAL AMOUNT" : "");
    }).join("")}</Row>`
  ].join("");
  const workbook = `<?xml version="1.0" encoding="UTF-8"?><?mso-application progid="Excel.Sheet"?><Workbook xmlns="urn:schemas-microsoft-com:office:spreadsheet" xmlns:ss="urn:schemas-microsoft-com:office:spreadsheet"><Worksheet ss:Name="SIL Report"><Table>${xmlRows}</Table></Worksheet></Workbook>`;
  const blob = new Blob([workbook], { type: "application/vnd.ms-excel;charset=utf-8" });
  const url = URL.createObjectURL(blob);
  const link = document.createElement("a");
  link.href = url;
  link.download = `${getSilReportFileName()}.xls`;
  document.body.appendChild(link);
  link.click();
  link.remove();
  window.setTimeout(() => URL.revokeObjectURL(url), 0);
}

function getMappedColumns(columns) {
  return columns.map(({ label, aliases }) => ({
    label,
    index: aliases
      .map((alias) => state.headers.findIndex((header) => normalizeHeader(header) === normalizeHeader(alias)))
      .find((index) => index >= 0) ?? -1
  }));
}

function getEmployeeSummaryColumns() {
  return EMPLOYEE_SUMMARY_HEADERS
    .map((label) => ({
      label: state.headers.find((header) => normalizeHeader(header) === normalizeHeader(label)),
      index: state.headers.findIndex((header) => normalizeHeader(header) === normalizeHeader(label))
    }))
    .filter((column) => column.index >= 0);
}

function getVisibleColumns() {
  if (isLeaveMonitoringSheet()) {
    return getMappedColumns([
      { label: "NO", aliases: ["NO"] },
      { label: "EMPCODE", aliases: ["EMPCODE"] },
      { label: "FULLNAME", aliases: ["FULLNAME", "FULL NAME"] },
      { label: "SECTION BLDG", aliases: ["SECTION BLDG"] },
      { label: "POSITION", aliases: ["POSITION"] },
      { label: "LEAVE TYPE", aliases: ["LEAVE TYPE"] },
      { label: "RELIEVER BY", aliases: ["RELIEVER BY"] },
      { label: "LEAVE START", aliases: ["LEAVE START"] },
      { label: "STATUS", aliases: ["STATUS"] },
    ]).filter((column) => column.index >= 0);
  }
  if (isIdrSheet()) {
    return getMappedColumns(IDR_TABLE_COLUMNS).filter((column) =>
      column.index >= 0
    );
  }
  if (isSilMasterlistSheet() || isReportsSilSheet()) {
    return getSilColumns().filter((column) => column.index >= 0);
  }
  if (isReportsMainFileReportSheet()) {
    return getReportsVisibleColumns();
  }
  if (isAbsentMonitoringDashboard()) {
    return state.headers.map((label, index) => ({ index, label }));
  }
  if (isTardinessSummaryDashboard()) {
    return getTardinessSummaryColumns().filter((column) => column.index >= 0);
  }
  if (isAttendanceDashboard()) {
    return getAttendanceMasterlistColumns().filter((column) => column.index >= 0);
  }
  if (isMasterlistDashboard()) {
    return getMasterlistColumns().filter((column) => column.index >= 0);
  }
  if (
    state.activeDashboard === "manning" &&
    !isManningConsolidatedSheet()
  ) {
    if (isManningMikaSheet()) {
      return getMappedColumns(MIKA_TABLE_COLUMNS).filter((column) =>
        column.index >= 0
      );
    }
    return getEmployeeSummaryColumns();
  }
  if (!isEmployeeSummarySheet()) {
    return state.headers.map((label, index) => ({ index, label }));
  }
  return getEmployeeSummaryColumns();
}

function isManningSheet() {
  const sheetName = normalizeHeader(state.sheetName);
  return state.activeDashboard === "manning" &&
    (sheetName === "manning" || sheetName === "manningsheet");
}

function isManningMikaSheet() {
  return state.activeDashboard === "manning" &&
    ["mika", "mikasheet"].includes(normalizeHeader(state.sheetName));
}

function isManningCrossTrainingSheet() {
  return state.activeDashboard === "manning" &&
    attendanceTabSpreadsheetNames.has(
      normalizeHeader(getActiveSource()?.spreadsheetName),
    ) &&
    normalizeHeader(state.sheetName) === "attendancecrosstraining";
}

function isManningAttendanceRelieverSheet() {
  return state.activeDashboard === "manning" &&
    attendanceTabSpreadsheetNames.has(
      normalizeHeader(getActiveSource()?.spreadsheetName),
    ) &&
    normalizeHeader(state.sheetName) === "attendancereliever";
}

function canEditManningRows() {
  return isManningSheet() || isManningCrossTrainingSheet() ||
    isManningAttendanceRelieverSheet() || isLeaveMonitoringSheet();
}

function getManningReferenceSource() {
  return state.sources.find((source) =>
    dashboardKey(source.category) === "manning" &&
    normalizeHeader(source.spreadsheetName) === "fgfgsandovaltransport" &&
    source.allowedSheets.some((name) =>
      ["manning", "manningsheet"].includes(normalizeHeader(name))
    )
  );
}

function isManningConsolidatedSheet() {
  return state.activeDashboard === "manning" &&
    ["consolidated", "consolidatedsheet", "mainconsolidated", "mainconsolidatedsheet"]
      .includes(normalizeHeader(state.sheetName));
}

function isMasterlistDashboard() {
  return state.activeDashboard === "masterlist";
}

function isMasterlistTemplateSheet() {
  return isMasterlistDashboard() &&
    normalizeHeader(state.sheetName) === "masterlisttemplate";
}

function isSilMasterlistSource() {
  const source = getActiveSource();
  return state.activeDashboard === "sil" &&
    normalizeHeader(source?.spreadsheetName) === normalizeHeader(SIL_SPREADSHEET_NAME);
}

function isMainFileSource() {
  const source = getActiveSource();
  return normalizeHeader(source?.spreadsheetName) === "mainfile";
}

function isAttendanceDashboard() {
  return state.activeDashboard === "attendance";
}

function isLeaveMonitoringSheet() {
  return dashboardKey(state.activeDashboard) === "leave monitoring" &&
    normalizeHeader(state.sheetName) === "leavemonitoring";
}

function isReportsMasterlistSource() {
  const source = getActiveSource();
  return state.activeDashboard === "others" &&
    normalizeHeader(source?.spreadsheetName) ===
      normalizeHeader(MEMBER_REPORT_SPREADSHEET_NAME);
}

function isReportsMasterlistTemplate() {
  return isReportsMasterlistSource() &&
    normalizeHeader(state.sheetName) === "masterlisttemplate";
}

function isReportsMasterlistMemberSheet() {
  return isReportsMasterlistTemplate() || isReportsSilSheet();
}

function updateMemberReportVisibility() {
  const isMemberReport = isReportsMasterlistMemberSheet();
  const isMasterlistTemplate = isMasterlistTemplateSheet();
  if (!isMasterlistTemplate) {
    state.masterlistSummaryOpen = false;
    state.masterlistAttritionOpen = false;
  }
  const isMasterlistSummary =
    state.masterlistSummaryOpen && isMasterlistTemplate;
  const isMasterlistAttrition =
    state.masterlistAttritionOpen && isMasterlistTemplate;
  const isReportsSil = isReportsSilSheet();
  els.memberReportView.classList.toggle(
    "hidden",
    !isMemberReport && !isMasterlistSummary,
  );
  els.masterlistSummaryToolbar.classList.toggle("hidden", !isMasterlistSummary);
  els.masterlistAttritionView.classList.toggle("hidden", !isMasterlistAttrition);
  els.reportsSilChartPanel.classList.toggle("hidden", !isReportsSil);
  els.tableCard.classList.toggle(
    "hidden",
    isMemberReport || isMasterlistSummary || isMasterlistAttrition || isReportsSil,
  );
}

function updateSectionFilterOptions() {
  const previousValue = els.sectionFilterSelect.value;
  els.sectionFilterSelect.innerHTML = "";

  const sectionIndex = getSectionFilterColumnIndex();
  const showFilter = sectionIndex >= 0;
  els.sectionFilterLabel.classList.toggle("hidden", !showFilter);
  if (sectionIndex < 0) {
    setSelectPlaceholder(els.sectionFilterSelect, "No area/section column");
    return;
  }

  const sectionValues = new Map();
  state.rows.forEach((row) => {
    const section = getDisplayedAreaAssignment(row, sectionIndex)
      .trim()
      .replace(/\s+/g, " ");
    const key = section.toLocaleLowerCase();
    if (section && !sectionValues.has(key)) sectionValues.set(key, section);
  });
  const sections = [...sectionValues.values()].sort((a, b) =>
    a.localeCompare(b, undefined, { sensitivity: "base" })
  );
  const allOption = document.createElement("option");
  allOption.value = "";
  allOption.textContent = "All areas/sections";
  els.sectionFilterSelect.appendChild(allOption);
  sections.forEach((section) => {
    const option = document.createElement("option");
    option.value = section;
    option.textContent = section;
    els.sectionFilterSelect.appendChild(option);
  });
  els.sectionFilterSelect.disabled = false;
  els.sectionFilterSelect.value = sections.find((section) =>
    section.toLowerCase() === previousValue.toLowerCase()
  ) || "";
}

function getAreaAssignmentColumnIndex() {
  return getAreaAssignmentColumnIndexFor(state.headers);
}

function getSectionFilterColumnIndex() {
  if (isAbsentMonitoringDashboard()) {
    return getTardinessColumnIndex([
      "SECTION-BLDG",
      "SECTION BLDG",
      "SECTION/BLDG",
    ]);
  }
  const isGroupedAttendanceSheet = isAttendanceGroupedDateSheet();
  return isMainFileSource() && !isGroupedAttendanceSheet
    ? getAreaAssignmentColumnIndex()
    : -1;
}

function getDisplayedAreaAssignment(row, sectionIndex = getAreaAssignmentColumnIndex()) {
  return getDisplayedCrossTrainingFieldValue(
    row,
    sectionIndex,
    "areaassignmentsection",
  );
}

function getDisplayedCrossTrainingFieldValue(row, columnIndex, field) {
  const value = String(row[columnIndex] ?? "");
  if (!isManningCrossTrainingSheet() || value.trim()) return value;
  const empCodeIndex = state.headers.findIndex((header) =>
    ["empcode", "employeecode", "employeeno"].includes(normalizeHeader(header))
  );
  const empCode = empCodeIndex >= 0
    ? String(row[empCodeIndex] ?? "").trim().toUpperCase()
    : "";
  const referenceEmployee = state.manningReferenceEmployees.get(empCode);
  return field === "areaassignmentsection"
    ? referenceEmployee?.area || value
    : field === "position"
    ? referenceEmployee?.position || value
    : value;
}

function getAreaAssignmentColumnIndexFor(headers) {
  const aliases = [
    "AREA ASSIGNMENT/SECTION",
    "AREA ASSIGNMENT",
    "SECTION",
    "AREA",
  ];
  return aliases
    .map((alias) =>
      headers.findIndex((header) =>
        normalizeHeader(header) === normalizeHeader(alias)
      )
    )
    .find((index) => index >= 0) ?? -1;
}

function normalizeAreaAssignment(value) {
  return String(value ?? "").trim().replace(/\s+/g, " ").toLocaleLowerCase();
}

function updateReportsDateFilterVisibility() {
  const showFilters = isReportsMainFileReportSheet();
  els.reportsFromDateLabel.classList.toggle("hidden", !showFilters);
  els.reportsToDateLabel.classList.toggle("hidden", !showFilters);
}

function isReportsMainFileReportSheet() {
  return state.activeDashboard === "others" &&
    isMainFileSource() &&
    normalizeHeader(state.sheetName) === "report";
}

function getReportsDateColumns() {
  const rawHeaderRow = state.rawRows[state.headerRowNumber - 1] || [];
  return state.headers.flatMap((label, index) => {
    if (
      index < REPORT_DATE_COLUMN_START_INDEX ||
      index > REPORT_DATE_COLUMN_END_INDEX
    ) return [];
    const date = parseDashboardDate(label, rawHeaderRow[index]);
    return date ? [{ label, index, date }] : [];
  });
}

function getReportsVisibleColumns() {
  const columns = state.headers.map((label, index) => ({ index, label }));
  if (!els.reportsFromDate.value && !els.reportsToDate.value) return columns;

  const dateColumns = getReportsDateColumns();
  const dateColumnIndices = new Set(dateColumns.map((column) => column.index));
  const selectedDateColumnIndices = new Set(
    getSelectedReportsDateColumns().map((column) => column.index),
  );
  return columns.filter((column) =>
    !dateColumnIndices.has(column.index) ||
    selectedDateColumnIndices.has(column.index)
  );
}

function getSelectedReportsDateColumns() {
  const dateColumns = getReportsDateColumns();
  const fromDate = parseDashboardDate(
    els.reportsFromDate.value,
    els.reportsFromDate.value,
  );
  const toDate = parseDashboardDate(
    els.reportsToDate.value,
    els.reportsToDate.value,
  );
  return dateColumns.filter(({ date }) =>
    (!fromDate || date >= fromDate) &&
    (!toDate || date <= toDate)
  );
}

function isSilMasterlistSheet() {
  return isSilMasterlistSource() &&
    normalizeHeader(state.sheetName) === normalizeHeader(SIL_SHEET_NAME);
}

function isReportsSilSheet() {
  return isReportsMasterlistSource() &&
    normalizeHeader(state.sheetName) === normalizeHeader(SIL_SHEET_NAME);
}

function isConsolidatedSheet() {
  const sheetName = normalizeHeader(state.sheetName);
  return sheetName === "consolidated" || sheetName === "consolidatedsheet";
}

function isEmployeeSummarySheet() {
  return isManningSheet() || isManningCrossTrainingSheet() ||
    isManningAttendanceRelieverSheet() || isMasterlistDashboard() ||
    isConsolidatedSheet();
}

function isTardinessSummaryDashboard() {
  return ["dashboard 2", "dashboard 3"].includes(
    dashboardKey(state.activeDashboard),
  );
}

function isIdrSheet() {
  return dashboardKey(state.activeDashboard).replace(/\s/g, "") ===
      "dashboard5" &&
    normalizeHeader(state.sheetName) === "idr";
}

function isAbsentMonitoringDashboard() {
  return dashboardKey(state.activeDashboard) === "dashboard 3";
}

function getMonitoringLabel() {
  return isAbsentMonitoringDashboard() ? "Absent" : "Tardiness";
}

function normalizeHeader(header) {
  return String(header).toLowerCase().replace(/[^a-z0-9]/g, "");
}

function getAbsentDetailsKey(employeeCode, date) {
  return JSON.stringify([
    state.spreadsheetId,
    String(date ?? "").trim(),
    String(employeeCode ?? "").trim().toUpperCase(),
  ]);
}

function getAbsentAttendanceIdentity(row) {
  if (!Array.isArray(row)) return null;
  const dateIndex = state.headers.findIndex((header) =>
    normalizeHeader(header) === "date"
  );
  const employeeCodeIndex = state.headers.findIndex((header) =>
    ["empcode", "employeecode"].includes(normalizeHeader(header))
  );
  const employeeCode = employeeCodeIndex >= 0
    ? String(row[employeeCodeIndex] ?? "").trim()
    : "";
  const date = dateIndex >= 0 ? String(row[dateIndex] ?? "").trim() : "";
  return employeeCode && date ? { employeeCode, date } : null;
}

function editableFieldName(header) {
  const field = normalizeHeader(header);
  return field === "postingnonposting" ? "posting" : field;
}

function getPlantillaDetailsCutoffIndex() {
  if (state.activeDashboard !== "manning") return -1;
  return state.headers.findIndex((header) =>
    normalizeHeader(header) === "completeaddress"
  );
}

function openDetailsDrawer(rowIndex) {
  const isTardinessSummary = isTardinessSummaryDashboard();
  const isAbsent = isAbsentMonitoringDashboard();
  const isIdr = isIdrSheet();
  const isLeaveMonitoring = isLeaveMonitoringSheet();
  if (
    !isAbsent &&
    !isEmployeeSummarySheet() &&
    !isTardinessSummary &&
    !isIdr &&
    !isLeaveMonitoring
  ) return;
  const row = state.rows[rowIndex];
  if (!row) return;

  state.tardinessEditRowIndex = null;
  state.absentDetailsRowIndex = isAbsent ? rowIndex : null;
  state.absentEditRowIndex = null;
  state.idrEditRowIndex = null;
  state.idrDetailsRowIndex = isIdr ? rowIndex : null;
  els.detailsEditActions.classList.add("hidden");
  els.cancelDetailsEditButton.classList.add("hidden");
  els.saveDetailsEditButton.classList.add("hidden");
  els.editIdrStatusRemarksButton.classList.toggle(
    "hidden",
    !isIdr && !(isAbsent && state.absentDetailsLoaded),
  );
  els.editIdrStatusRemarksButton.setAttribute(
    "aria-label",
    isAbsent ? "Edit absent details" : "Edit status and remarks",
  );
  els.editIdrStatusRemarksButton.title = isAbsent
    ? "Edit absent details"
    : "Edit status and remarks";
  const masterlistColumns = isMasterlistDashboard() ? getMasterlistColumns() : [];
  const tardinessColumns = isTardinessSummary
    ? getTardinessSummaryColumns()
    : [];
  const idrColumns = isIdr ? getMappedColumns(IDR_TABLE_COLUMNS) : [];
  const fullNameIndex = isTardinessSummary
    ? tardinessColumns.find((column) => column.label === "FULL NAME")?.index ?? -1
    : isIdr
    ? idrColumns.find((column) => column.label === "FULL NAME")?.index ?? -1
    : masterlistColumns.find((column) => column.label === "FULL NAME")?.index
      ?? state.headers.findIndex((header) => normalizeHeader(header) === "fullname");
  const employeeCodeIndex = isTardinessSummary
    ? tardinessColumns.find((column) => column.label === "EMPCODE")?.index ?? -1
    : isIdr
    ? idrColumns.find((column) => column.label === "EMPLOC")?.index ?? -1
    : masterlistColumns.find((column) => column.label === "EMPCODE")?.index
      ?? state.headers.findIndex((header) => normalizeHeader(header) === "empcode");
  const fullName = fullNameIndex >= 0 && row[fullNameIndex] ? String(row[fullNameIndex]) : "";
  els.detailsTitle.textContent = fullName ||
    (isTardinessSummary
      ? `${getMonitoringLabel()} record`
      : isAbsent
      ? "Absent record"
      : isIdr
      ? "IDR record"
      : "Employee details");
  const initials = fullName.trim().split(/\s+/).filter(Boolean).slice(0, 2).map((part) => part.charAt(0).toUpperCase()).join("");
  els.detailsAvatar.textContent = initials || "?";
  document.querySelector("#detailsDrawer .eyebrow").textContent = isAbsent
    ? "Absent record"
    : isIdr
    ? "Incident record"
    : isLeaveMonitoring
    ? "Leave record"
    : "Employee record";
  els.detailsSubtitle.textContent = employeeCodeIndex >= 0 && row[employeeCodeIndex]
    ? `${isIdr ? "EMPLOC" : "Employee code"}: ${row[employeeCodeIndex]}`
    : "";
  document.querySelector("#detailsSectionTitle").textContent = isMasterlistDashboard()
    ? "View details"
    : isAbsent
    ? "Absent details"
    : isTardinessSummary
    ? `${getMonitoringLabel()} details`
    : isIdr
    ? "Incident details"
    : isLeaveMonitoring
    ? "Leave details"
    : "Personal details";
  els.detailsFields.innerHTML = "";

  const hiddenColumns = isAbsentMonitoringDashboard()
    ? new Set(["empcode", "fullname"])
    : isMasterlistDashboard()
    ? new Set(MASTERLIST_SUMMARY_COLUMNS.flatMap(({ aliases }) => aliases.map(normalizeHeader)))
    : isTardinessSummary
    ? new Set(TARDINESS_SUMMARY_COLUMNS.flatMap(({ aliases }) => aliases.map(normalizeHeader)))
    : isIdr
    ? new Set(IDR_TABLE_COLUMNS.flatMap(({ aliases }) =>
      aliases.map(normalizeHeader)
    ))
    : isLeaveMonitoring
    ? new Set([
      "no",
      "empcode",
      "fullname",
      "sectionbldg",
      "position",
      "leavetype",
      "relieverby",
      "leavestart",
      "status",
    ])
    : new Set(["empcode", "fullname", "lastday", "transferstatus"]);
  const rawRow = state.rawRows[state.rowNumbers[rowIndex] - 1] || [];
  const detailsCutoffIndex = getPlantillaDetailsCutoffIndex();
  state.headers.forEach((header, index) => {
    if (detailsCutoffIndex >= 0 && index > detailsCutoffIndex) return;
    const normalizedHeader = normalizeHeader(header);
    if (hiddenColumns.has(normalizedHeader) || /^no\d*$/.test(normalizedHeader) || String(header).trim() === "%") return;
    const item = document.createElement("div");
    item.className = "detail-item";
    item.dataset.detailField = normalizedHeader;
    const label = document.createElement("dt");
    label.textContent = formatDetailLabel(header || `Column ${index + 1}`);
    const value = document.createElement("dd");
    value.textContent = (
      isManningCrossTrainingSheet() &&
          ["areaassignmentsection", "position"].includes(normalizedHeader)
        ? getDisplayedCrossTrainingFieldValue(row, index, normalizedHeader)
        : formatDashboardCell(row[index], rawRow[index], header)
    ).trim() || "—";
    item.append(label, value);
    els.detailsFields.appendChild(item);
  });

  if (isAbsent) {
    const identity = getAbsentAttendanceIdentity(row);
    const details = identity
      ? state.absentDetailsByKey.get(
        getAbsentDetailsKey(identity.employeeCode, identity.date),
      ) || {}
      : {};
    ABSENT_DETAIL_FIELDS.forEach(({ field, label }) => {
      const item = document.createElement("div");
      item.className = "detail-item";
      item.dataset.detailField = field;
      const term = document.createElement("dt");
      term.textContent = label;
      const value = document.createElement("dd");
      value.textContent = state.absentDetailsLoaded
        ? String(details[field] ?? "").trim() || "—"
        : "Saved details are unavailable";
      item.append(term, value);
      els.detailsFields.appendChild(item);
    });
  }

  if (!els.detailsFields.children.length) {
    const emptyMessage = document.createElement("p");
    emptyMessage.className = "drawer-empty";
    emptyMessage.textContent = "There are no additional fields for this employee.";
    els.detailsFields.appendChild(emptyMessage);
  }
  els.detailsDrawer.showModal();
}

function openAbsentDetailsEditDrawer() {
  if (!isAbsentMonitoringDashboard() || !state.absentDetailsLoaded) {
    toast("Saved Absent details are unavailable. Refresh and try again.");
    return;
  }
  const rowIndex = state.absentDetailsRowIndex;
  const row = Number.isInteger(rowIndex) ? state.rows[rowIndex] : null;
  const identity = getAbsentAttendanceIdentity(row);
  if (!row || !identity) {
    toast("This record needs an employee code and absence date before its details can be edited.");
    return;
  }
  const details = state.absentDetailsByKey.get(
    getAbsentDetailsKey(identity.employeeCode, identity.date),
  ) || {};
  state.absentEditRowIndex = rowIndex;
  state.idrEditRowIndex = null;
  els.editIdrStatusRemarksButton.classList.add("hidden");
  els.detailsEditActions.classList.remove("hidden");
  els.cancelDetailsEditButton.classList.remove("hidden");
  els.saveDetailsEditButton.classList.remove("hidden");
  els.detailsTitle.textContent = String(
    row[state.headers.findIndex((header) =>
      normalizeHeader(header) === "fullname"
    )] ?? "",
  ).trim() || "Absent record";
  document.querySelector("#detailsSectionTitle").textContent =
    "Edit absent details";
  els.detailsFields.replaceChildren();

  ABSENT_DETAIL_FIELDS.forEach(({ field, label, type }) => {
    const item = document.createElement("div");
    item.className = "detail-item";
    item.dataset.detailField = field;
    const term = document.createElement("dt");
    term.textContent = label;
    const description = document.createElement("dd");
    const control = type === "textarea"
      ? document.createElement("textarea")
      : type === "text"
      ? document.createElement("input")
      : document.createElement("select");
    control.className = "detail-edit-input";
    control.classList.add("absent-detail-edit-input");
    control.dataset.absentDetailField = field;
    const originalValue = String(details[field] ?? "");
    control.dataset.originalValue = originalValue;

    if (control instanceof HTMLSelectElement) {
      const emptyOption = document.createElement("option");
      emptyOption.value = "";
      emptyOption.textContent = "Select...";
      control.appendChild(emptyOption);
      const options = type === "leaveType"
        ? getDashboardDropdownOptionValues(
          field,
          ABSENT_LEAVE_TYPE_OPTIONS,
        )
        : ABSENT_YES_NO_OPTIONS;
      if (originalValue && !options.includes(originalValue)) {
        options.push(originalValue);
      }
      options.forEach((value) => {
        const option = document.createElement("option");
        option.value = value;
        option.textContent = value;
        control.appendChild(option);
      });
      control.value = originalValue;
    } else {
      if (control instanceof HTMLInputElement) {
        control.type = "text";
        control.autocomplete = "off";
      } else {
        control.rows = 3;
      }
      control.maxLength = 5000;
      control.value = originalValue;
    }

    description.appendChild(
      type === "leaveType"
        ? addDropdownOptionEditor(control, field, label)
        : control,
    );
    item.append(term, description);
    els.detailsFields.appendChild(item);
  });

  els.detailsEditActions.classList.remove("hidden");
  els.saveDetailsEditButton.disabled = false;
  els.saveDetailsEditButton.textContent = "Save changes";
  els.detailsDrawer.showModal();
}

function getIdrFieldColumnIndex(fieldName) {
  const field = IDR_ENTRY_FIELDS.find(({ field: name }) => name === fieldName);
  if (!field) return -1;
  const matches = state.headers.flatMap((header, index) =>
    field.aliases.some((alias) =>
      normalizeHeader(alias) === normalizeHeader(header)
    )
      ? [index]
      : []
  );
  return matches.length === 1 ? matches[0] : -1;
}

function openIdrStatusRemarksEditDrawer() {
  if (!isIdrSheet()) return;
  const rowIndex = state.idrDetailsRowIndex;
  const row = Number.isInteger(rowIndex) ? state.rows[rowIndex] : null;
  const rowNumber = Number.isInteger(rowIndex)
    ? state.rowNumbers[rowIndex]
    : null;
  const emplocIndex = getIdrFieldColumnIndex("emploc");
  const fields = ["status", "remarks"].map((field) => ({
    field,
    index: getIdrFieldColumnIndex(field),
    item: els.detailsFields.querySelector(
      `[data-detail-field="${field}"]`,
    ),
  }));
  if (
    !row ||
    !Number.isInteger(rowNumber) ||
    emplocIndex < 0 ||
    fields.some(({ index, item }) => index < 0 || !item?.querySelector("dd"))
  ) {
    toast("Cannot edit this IDR record. Refresh and verify that EMPLOC, STATUS, and REMARKS columns are present.");
    return;
  }
  const emploc = String(row[emplocIndex] ?? "").trim();
  if (!emploc) {
    toast("This IDR record has no EMPLOC. Refresh the table and try again.");
    return;
  }

  state.idrEditRowIndex = rowIndex;
  state.idrEditRowSnapshot = row.map((value) => String(value ?? ""));
  state.idrEditEmpLoc = emploc;
  document.querySelector("#detailsSectionTitle").textContent =
    "Edit incident status and remarks";
  fields.forEach(({ field, index, item }) => {
    const originalValue = String(row[index] ?? "").trim().toUpperCase();
    const values = [...(IDR_DROPDOWN_OPTIONS[field] || [])];
    if (
      originalValue &&
      !values.some((value) => value.toUpperCase() === originalValue)
    ) {
      values.unshift(originalValue);
    }
    const select = document.createElement("select");
    select.className = "detail-edit-input";
    select.dataset.idrEditField = field;
    select.dataset.originalValue = originalValue;
    select.setAttribute("aria-label", field === "status" ? "Status" : "Remarks");
    const placeholder = document.createElement("option");
    placeholder.value = "";
    placeholder.textContent = `SELECT ${field.toUpperCase()}`;
    select.appendChild(placeholder);
    values.forEach((value) => {
      const option = document.createElement("option");
      option.value = value;
      option.textContent = value;
      select.appendChild(option);
    });
    select.value = originalValue;
    item.querySelector("dd").replaceChildren(select);
  });
  els.editIdrStatusRemarksButton.classList.add("hidden");
  els.detailsEditActions.classList.remove("hidden");
  els.cancelDetailsEditButton.classList.remove("hidden");
  els.saveDetailsEditButton.classList.remove("hidden");
  els.saveDetailsEditButton.disabled = false;
  els.saveDetailsEditButton.textContent = "Save changes";
  fields[0].item.querySelector("select")?.focus();
}

async function saveIdrStatusRemarks() {
  if (state.savingIdrRow) return;
  const rowIndex = state.idrEditRowIndex;
  const recordSnapshot = state.idrEditRowSnapshot;
  const emploc = state.idrEditEmpLoc;
  if (
    !Number.isInteger(rowIndex) ||
    !Array.isArray(recordSnapshot) ||
    !emploc
  ) {
    toast("The selected IDR record is no longer available. Refresh and try again.");
    return;
  }

  const changes = Array.from(
    els.detailsFields.querySelectorAll("[data-idr-edit-field]"),
  ).flatMap((control) => {
    const value = control.value.trim().toUpperCase();
    return value !== control.dataset.originalValue
      ? [{ field: control.dataset.idrEditField, value }]
      : [];
  });
  if (!changes.length) {
    els.detailsDrawer.close();
    toast("No changes to save.");
    return;
  }

  const spreadsheetId = state.spreadsheetId;
  const sheetName = state.sheetName;
  const dataLoadId = state.dataLoadId;
  state.savingIdrRow = true;
  els.saveDetailsEditButton.disabled = true;
  els.saveDetailsEditButton.textContent = "Saving...";
  els.cancelDetailsEditButton.disabled = true;
  els.closeDetailsDrawerButton.disabled = true;
  try {
    const result = await api("idrRowUpdate", {
      sheetName,
      emploc,
      recordSnapshot,
      changes,
    }, {
      onQueued: () => {
        els.saveDetailsEditButton.textContent = "Queued...";
      },
    });
    if (result?.unchanged) {
      els.detailsDrawer.close();
      toast("No changes to save.");
      return;
    }
    if (
      state.spreadsheetId !== spreadsheetId ||
      state.sheetName !== sheetName ||
      state.dataLoadId !== dataLoadId
    ) {
      els.detailsDrawer.close();
      toast("IDR status and remarks saved.");
      return;
    }
    els.saveDetailsEditButton.textContent = "Saved...";
    const refreshed = await loadSheetData(dataLoadId);
    els.detailsDrawer.close();
    toast(refreshed
      ? "IDR status and remarks updated."
      : "IDR status and remarks saved, but the table could not refresh. Use Refresh to reload it.");
  } catch (error) {
    toast(error.message || "Could not update the IDR status and remarks.");
  } finally {
    state.savingIdrRow = false;
    els.saveDetailsEditButton.disabled = false;
    els.saveDetailsEditButton.textContent = "Save changes";
    els.cancelDetailsEditButton.disabled = false;
    els.closeDetailsDrawerButton.disabled = false;
    applyPendingAppUpdate();
  }
}

function getTardinessLateRange(label) {
  const match = /(?:^|\D)([0-6])(?=\D|$)/.exec(String(label ?? ""));
  return match ? TARDINESS_LATE_RANGES[match[1]] : "";
}

async function saveAbsentDetails() {
  if (state.savingAbsentDetails) return;
  const rowIndex = state.absentEditRowIndex;
  const row = Number.isInteger(rowIndex) ? state.rows[rowIndex] : null;
  const identity = getAbsentAttendanceIdentity(row);
  if (!row || !identity) {
    toast("The selected absent record is no longer available. Refresh and try again.");
    return;
  }
  const changes = Array.from(
    els.detailsFields.querySelectorAll("[data-absent-detail-field]"),
  ).flatMap((control) => {
    const field = control.dataset.absentDetailField;
    const value = control.value.trim();
    return field && value !== control.dataset.originalValue.trim()
      ? [{ field, value }]
      : [];
  });
  if (!changes.length) {
    els.detailsDrawer.close();
    toast("No changes to save.");
    return;
  }

  const spreadsheetId = state.spreadsheetId;
  const dataLoadId = state.dataLoadId;
  state.savingAbsentDetails = true;
  els.saveDetailsEditButton.disabled = true;
  els.saveDetailsEditButton.textContent = "Saving...";
  els.cancelDetailsEditButton.disabled = true;
  els.closeDetailsDrawerButton.disabled = true;
  try {
    const result = await api("absentDetailsUpdate", {
      employeeCode: identity.employeeCode,
      date: identity.date,
      changes,
    });
    if (result?.unchanged) {
      els.detailsDrawer.close();
      toast("No changes to save.");
      return;
    }
    if (
      state.spreadsheetId !== spreadsheetId ||
      state.dataLoadId !== dataLoadId
    ) {
      els.detailsDrawer.close();
      toast("Absent details saved.");
      return;
    }
    const key = getAbsentDetailsKey(identity.employeeCode, identity.date);
    const savedValues = {
      ...(state.absentDetailsByKey.get(key) || {}),
    };
    changes.forEach(({ field, value }) => {
      savedValues[field] = value;
    });
    state.absentDetailsByKey.set(key, savedValues);
    els.detailsDrawer.close();
    toast("Absent details updated.");
  } catch (error) {
    toast(error.message || "Could not save Absent Monitoring details.");
  } finally {
    state.savingAbsentDetails = false;
    els.saveDetailsEditButton.disabled = false;
    els.saveDetailsEditButton.textContent = "Save changes";
    els.cancelDetailsEditButton.disabled = false;
    els.closeDetailsDrawerButton.disabled = false;
    updateCrudControls();
    updateRefreshButton();
    applyPendingAppUpdate();
  }
}

function openTardinessEditDrawer(rowIndex) {
  if (
    !isTardinessSummaryDashboard() || isAbsentMonitoringDashboard()
  ) return;
  const monitoringLabel = getMonitoringLabel();
  const row = state.rows[rowIndex];
  if (!row) return;

  const editColumns = TARDINESS_EDITABLE_FIELDS.map((field) => ({
    ...field,
    index: getTardinessColumnIndex(field.aliases),
  }));
  const missingColumns = editColumns
    .filter((field) => field.index < 0)
    .map((field) => field.label);
  const employeeCodeIndex = getTardinessColumnIndex([
    "EMPCODE",
    "EMPLOYEE CODE",
    "EMP CODE",
  ]);
  const fullNameIndex = getTardinessColumnIndex([
    "FULLNAME",
    "FULL NAME",
    "EMPLOYEE NAME",
    "NAME",
  ]);
  if (employeeCodeIndex < 0) missingColumns.push("EMPCODE");
  if (getTardinessColumnIndex(["LATE RANGE"]) < 0) {
    missingColumns.push("LATE RANGE");
  }
  if (missingColumns.length) {
    toast(`Cannot edit this row. Missing or duplicate columns: ${missingColumns.join(", ")}.`);
    return;
  }

  const employeeCode = String(row[employeeCodeIndex] ?? "").trim();
  const rowNumber = state.rowNumbers[rowIndex];
  if (!employeeCode || !Number.isInteger(rowNumber)) {
    toast(`This ${monitoringLabel.toLowerCase()} row is missing a valid EMPCODE or row number. Refresh and try again.`);
    return;
  }

  const fullName = fullNameIndex >= 0
    ? String(row[fullNameIndex] ?? "").trim()
    : "";
  state.tardinessEditRowIndex = rowIndex;
  state.tardinessEditRowSnapshot = row.map((value) => String(value ?? ""));
  state.tardinessEditEmpCode = employeeCode;
  els.cancelDetailsEditButton.classList.remove("hidden");
  els.saveDetailsEditButton.classList.remove("hidden");
  els.detailsTitle.textContent = fullName || `${monitoringLabel} record`;
  els.detailsAvatar.textContent = fullName
    .split(/\s+/)
    .filter(Boolean)
    .slice(0, 2)
    .map((part) => part.charAt(0).toUpperCase())
    .join("") || "?";
  els.detailsSubtitle.textContent = `Employee code: ${employeeCode}`;
  document.querySelector("#detailsSectionTitle").textContent =
    `Edit ${monitoringLabel.toLowerCase()} details`;
  els.detailsFields.replaceChildren();

  let labelInput = null;
  editColumns.forEach(({ field, label, index, options }) => {
    const item = document.createElement("div");
    item.className = "detail-item";
    const term = document.createElement("dt");
    term.textContent = label;
    const description = document.createElement("dd");
    const input = document.createElement(options ? "select" : "input");
    input.className = "detail-edit-input";
    const originalValue = String(row[index] ?? "").toUpperCase();
    if (options) {
      options.forEach(({ value, label: optionLabel, disabled }) => {
        const option = document.createElement("option");
        option.value = value;
        option.textContent = optionLabel;
        option.disabled = Boolean(disabled);
        input.appendChild(option);
      });
      input.value = originalValue;
    } else {
      input.type = "text";
      input.maxLength = 5000;
      input.autocomplete = "off";
      input.value = originalValue;
      input.addEventListener("input", () => {
        input.value = input.value.toUpperCase();
      });
    }
    input.dataset.tardinessField = field;
    input.dataset.originalValue = originalValue;
    if (field === "label") labelInput = input;
    description.appendChild(input instanceof HTMLSelectElement
      ? addDropdownOptionEditor(input, field, label)
      : input);
    item.append(term, description);
    els.detailsFields.appendChild(item);
  });

  const rangeItem = document.createElement("div");
  rangeItem.className = "detail-item";
  const rangeTerm = document.createElement("dt");
  rangeTerm.textContent = "LATE RANGE (AUTO)";
  const rangeDescription = document.createElement("dd");
  const rangeInput = document.createElement("input");
  rangeInput.className = "detail-edit-input";
  rangeInput.type = "text";
  rangeInput.readOnly = true;
  rangeInput.setAttribute("aria-label", "Calculated late range");
  const updateLateRangePreview = () => {
    rangeInput.value = getTardinessLateRange(labelInput?.value || "") || "—";
  };
  updateLateRangePreview();
  labelInput?.addEventListener("input", updateLateRangePreview);
  rangeDescription.appendChild(rangeInput);
  rangeItem.append(rangeTerm, rangeDescription);
  els.detailsFields.appendChild(rangeItem);

  els.detailsEditActions.classList.remove("hidden");
  els.saveDetailsEditButton.disabled = false;
  els.saveDetailsEditButton.textContent = "Save changes";
  els.detailsDrawer.showModal();
}

async function saveTardinessRow() {
  if (state.savingTardinessRow) return;
  const monitoringLabel = getMonitoringLabel();
  const rowIndex = state.tardinessEditRowIndex;
  const employeeCode = state.tardinessEditEmpCode;
  const recordSnapshot = state.tardinessEditRowSnapshot;
  if (
    !Number.isInteger(rowIndex) ||
    !employeeCode ||
    !Array.isArray(recordSnapshot)
  ) {
    toast(`The selected ${monitoringLabel.toLowerCase()} row is no longer available. Refresh and try again.`);
    return;
  }

  const changes = Array.from(
    els.detailsFields.querySelectorAll("[data-tardiness-field]"),
  ).flatMap((input) => {
    const value = input.value.toUpperCase();
    return value !== input.dataset.originalValue
      ? [{ field: input.dataset.tardinessField, value }]
      : [];
  });
  const spreadsheetId = state.spreadsheetId;
  const sheetName = state.sheetName;
  const dataLoadId = state.dataLoadId;
  state.savingTardinessRow = true;
  els.saveDetailsEditButton.disabled = true;
  els.saveDetailsEditButton.textContent = "Saving...";
  try {
    const result = await api("tardinessRowUpdate", {
      sheetName,
      empCode: employeeCode,
      recordSnapshot,
      changes,
    }, {
      onQueued: () => {
        els.saveDetailsEditButton.textContent = "Queued...";
      },
    });
    if (result?.unchanged) {
      els.detailsDrawer.close();
      toast("No changes to save.");
      return;
    }
    if (
      state.spreadsheetId !== spreadsheetId ||
      state.sheetName !== sheetName ||
      state.dataLoadId !== dataLoadId
    ) {
      els.detailsDrawer.close();
      toast(`${monitoringLabel} row saved.`);
      return;
    }
    els.saveDetailsEditButton.textContent = "Saved...";
    const refreshed = await loadSheetData(dataLoadId);
    els.detailsDrawer.close();
    toast(refreshed
      ? `${monitoringLabel} row updated.`
      : `${monitoringLabel} row saved, but the table could not refresh. Use Refresh to reload it.`);
  } catch (error) {
    toast(error.message || `Could not save this ${monitoringLabel.toLowerCase()} row.`);
  } finally {
    state.savingTardinessRow = false;
    els.saveDetailsEditButton.disabled = false;
    els.saveDetailsEditButton.textContent = "Save changes";
    updateCrudControls();
    updateRefreshButton();
    applyPendingAppUpdate();
  }
}

function formatDetailLabel(header) {
  return String(header).toLowerCase().replace(/(^|[\s/(-])([a-z])/g, (match, prefix, letter) => `${prefix}${letter.toUpperCase()}`);
}

function toast(message) {
  showNoticeModal(message);
}

function showNoticeModal(message, title = "Notification", onClose) {
  els.noticeTitle.textContent = title;
  els.noticeMessage.textContent = message;
  if (onClose) els.noticeDialog.addEventListener("close", onClose, { once: true });
  if (!els.noticeDialog.open) els.noticeDialog.showModal();
}

function confirmModal(message) {
  if (els.confirmDialog.open) return Promise.resolve(false);
  els.confirmMessage.textContent = message;
  els.confirmDialog.returnValue = "";
  return new Promise((resolve) => {
    els.confirmDialog.addEventListener("close", () => {
      resolve(els.confirmDialog.returnValue === "confirm");
    }, { once: true });
    els.confirmDialog.showModal();
  });
}
