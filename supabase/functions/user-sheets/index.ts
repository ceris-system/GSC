import { adminClient, requireUser } from "../_shared/auth.ts";
import {
  corsHeaders,
  errorResponse,
  HttpError,
  jsonResponse,
  readJson,
} from "../_shared/http.ts";
import {
  googleApi,
  googleDriveApi,
  spreadsheetMetadataPath,
} from "../_shared/google.ts";

type SheetMetadata = {
  sheets?: Array<{
    merges?: GridRange[];
    properties?: {
      sheetId?: number;
      title?: string;
      gridProperties?: { rowCount?: number; columnCount?: number };
    };
  }>;
};
type GridRange = {
  sheetId?: number;
  startRowIndex?: number;
  endRowIndex?: number;
  startColumnIndex?: number;
  endColumnIndex?: number;
};

type EditableChange = { field: string; value: string };
type DashboardSheetProperties = {
  sheetId: number;
  gridProperties?: { rowCount?: number; columnCount?: number };
};
type MomRow = {
  dateWeek: string;
  concern: string;
  action: string;
  responsible: string;
  dateOfImplementation: string;
  statusRemarks: string;
};
type DropdownOptions = { areaAssignments: string[]; positions: string[] };
type DashboardDropdownOptions = {
  options: Record<string, string[]>;
  hiddenOptions: Record<string, string[]>;
};
type EmployeeTable = {
  values: unknown[][];
  headerRowIndex: number;
  headers: string[];
  empCodeColumnIndex: number;
};

const dashboardDateNumberFormat = "mmmm d, yyyy";
const maxTardinessImportRows = 500;
const maxAbsentArchiveRows = 10_000;
const attendanceMaxColumnIndex = 701;
const googleSheetsMaxColumnIndex = 18277;
const manningSectionSummarySpreadsheetId =
  "1gV172bVQ99f5GObYjmPsi8sElzPssMdDv0R3Ztm9oNw";
const manningSectionSummarySheetNames = [
  "CONSOLIDATED",
  "CROSSTRAINEE / RELIEVERGENWORKER / RELIEVERFLO",
];
const attendanceCrossTrainingFields = [
  { field: "shift", label: "SHIFT", offset: 0 },
  { field: "astat", label: "A.STAT", offset: 1 },
  { field: "areaofcrosstrain", label: "AREA OF CROSS TRAIN", offset: 2 },
  { field: "remarks", label: "REMARKS", offset: 3 },
];
const attendanceManningFields = [
  { field: "shift", label: "SHIFT", offset: 0 },
  { field: "astat", label: "A.STAT", offset: 1 },
];
const attendanceManningShiftOnlyFields = [
  { field: "shift", label: "SHIFT", offset: 0 },
];
const attendanceManningStatusOnlyFields = [
  { field: "astat", label: "A.STAT", offset: 0 },
];
const attendanceCrossTrainingLegacyFields = [
  { field: "astat", label: "A.STAT", offset: 0 },
  { field: "areaofcrosstrain", label: "AREA OF CROSS TRAIN", offset: 1 },
  { field: "remarks", label: "REMARKS", offset: 2 },
];
const attendanceRelieverFields = [
  { field: "shift", label: "SHIFT", offset: 0 },
  { field: "astat", label: "A.STAT", offset: 1 },
  { field: "areaofreliever", label: "AREA OF RELIEVER", offset: 2 },
  { field: "nameofreliever", label: "NAME OF RELIEVER", offset: 3 },
];
const attendanceRelieverLegacyFields = [
  { field: "astat", label: "A.STAT", offset: 0 },
  { field: "areaofreliever", label: "AREA OF RELIEVER", offset: 1 },
  { field: "nameofreliever", label: "NAME OF RELIEVER", offset: 2 },
];
const attendanceSyncSpreadsheetNames = [
  "COORDINATOR / SALESMARKETING",
  "FG / FGSANDOVAL / TRANSPORT",
  "FLO / RM / PREWEIGHING / PM / WASHING",
  "WIP / COMPLIANCE",
];
const attendanceSyncSheetNames = new Set([
  "attendancecrosstraining",
  "attendancereliever",
]);
const attendanceRowEditSpreadsheetNames = new Set([
  "mainfile",
  ...attendanceSyncSpreadsheetNames.map((name) =>
    name.toLowerCase().replace(/[^a-z0-9]/g, "")
  ),
]);
const lookupSpreadsheetId = "1gV172bVQ99f5GObYjmPsi8sElzPssMdDv0R3Ztm9oNw";
const mikaUploadSpreadsheetId = "1Q8F0RZgX2so2Gu20MaX3BtMdavg81BviwdknKy6iU7I";
const qualifySpreadsheetId =
  "1WB1G4rD7mQJEyTc5anjo5nPxXhfFSoMX6Vltyvy7xOw";
const absentMonitoringSheetName = "ABSENT MONITORING";
const queuedEditActions = new Set([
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
const absentMonitoringFields = [
  "month",
  "week",
  "date",
  "empcode",
  "fullname",
  "sectionbldg",
  "position",
  "occurrence",
  "relievers",
  "specificreasonofabsent",
  "typeofleave",
  "withinformtocoordinator",
  "withleaveform",
  "remarks",
  "transfertoidr",
];
const absentMonitoringHeaderLabels: Record<string, string> = {
  month: "MONTH",
  week: "WEEK",
  date: "DATE",
  empcode: "EMPCODE",
  fullname: "FULL NAME",
  sectionbldg: "SECTION-BLDG",
  position: "POSITION",
  occurrence: "OCCURRENCE",
  relievers: "RELIEVERS",
  specificreasonofabsent: "SPECIFIC REASON OF ABSENT",
  typeofleave: "TYPE OF LEAVE",
  withinformtocoordinator: "WITH INFORM TO COOR",
  withleaveform: "WITH LEAVE FORM",
  remarks: "REMARKS",
  transfertoidr: "TRANSFER TO IDR",
};
const absentMonitoringCoreFields = [
  "month",
  "week",
  "date",
  "empcode",
  "fullname",
  "sectionbldg",
  "position",
  "occurrence",
];
const maxAbsentMonitoringRows = 10000;
const areaAssignmentsBySpreadsheetName: Record<string, string[]> = {
  coordinator: [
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
  wipcompliance: ["WIP", "COMPLIANCE", "WIP - SEASONAL"],
  coordinatorsalesmarketing: ["COORDINATOR", "SALES"],
  salesmarketing: ["SALES"],
  crosstraineerelievergenworkerrelieverflo: [
    "CROSS TRAINEE - PM",
    "RELIEVER - GEN WORKER",
    "COMPLIANCE - RELIEVER",
    "FLO - BUFFER",
  ],
  flormpreweighingpmwashing: [
    "FLO",
    "RAW MAT",
    "PRE-WEIGHING",
    "PM",
    "WASHING AREA",
  ],
  fgfgsandovaltransport: ["FG", "FG-SANDOVAL", "TRANSPORT"],
};
const appendFields = new Set([
  "empcode",
  "fullname",
  "status",
  "posting",
  "lastday",
  "coorremarks",
  "areaassignmentsection",
  "position",
  "dateofinternalorientation",
  "dateofpreemploymentorientation",
  "datehired",
  "empstatus",
  "contactnumber",
  "sex",
  "civilstat",
  "completeaddress",
]);
const manningDateFields = new Set([
  "lastday",
  "dateofinternalorientation",
  "dateofpreemploymentorientation",
  "datehired",
]);
const manningDropdownDefaults: Record<string, string[]> = {
  empstatus: ["REGULAR", "PROBATIONARY", "RELIEVER", "CROSS TRAINEE"],
  sex: ["MALE", "FEMALE"],
  civilstat: ["MARRIED", "SINGLE"],
};
const masterlistNewEntryFieldAliases: Record<string, string[]> = {
  empcode: ["empcode"],
  fullname: ["fullname"],
  clientdeployment: ["clientdeployment"],
  plantwarehouselocation: ["plantwarehouselocation"],
  department: ["department"],
  area: ["area", "areaassignmentsection", "areaassignment", "section"],
  position: ["position"],
  dateofinternalorientation: ["dateofinternalorientation"],
  dateofpreemploymentorientation: ["dateofpreemploymentorientation"],
  datehired: ["datehired", "dateofhire", "hiringdate"],
  empstatus: ["empstatus", "employeestatus", "employmentstatus"],
};
const masterlistNewEntryFields = new Set(
  Object.values(masterlistNewEntryFieldAliases).flat(),
);
const masterlistEditFields = new Set([
  "DEPARTMENT",
  "AREA",
  "AREA ASSIGNMENT/SECTION",
  "AREA ASSIGNMENT",
  "SECTION",
  "POSITION",
  "DATE OF INTERNAL ORIENTATION",
  "DATE OF PRE-EMPLOYMENT ORIENTATION",
  "DATE HIRED",
  "DATE OF HIRE",
  "HIRING DATE",
  "EMP STATUS",
  "EMPLOYEE STATUS",
  "EMPLOYMENT STATUS",
  "STATUS",
  "DATE OF INTERNAL REFRESHER (1ST) INCLUDE MMC TRAINING (OSH, BCR,GMP, BFS,WM,HM & ALLERGEN)",
  "DATE OF INTERNAL REFRESHER (2ND) INCLUDE MMC TRAINING",
  "DATE OF MMC REFRESHER (1ST)",
  "DATE OF MMC REFRESHER (2ND)",
  "MONTH OF HIRED",
  "D_REG",
  "CONTACT NUMBER",
  "D_BIRTH",
  "SEX",
  "CIVILSTAT",
  "COMPLETE ADDRESS",
  "MUNICIPALITY",
  "RATE",
].map(normalizeHeader));
const masterlistInactiveEditFields = new Set([
  "LAST DAY",
  "REASON",
  "REASON DETAILED",
  "DOCUMENT STATUS",
  "LACKING",
  "CLEARANCE SUBMITTED DATE",
  "WITH HOLD LAST SALARY AMOUNT",
  "CUT OFF HOLD",
].map(normalizeHeader));
const masterlistStatusFields = new Set([
  "EMP STATUS",
  "EMPLOYEE STATUS",
  "EMPLOYMENT STATUS",
  "STATUS",
].map(normalizeHeader));
const masterlistRecordStatusFields = new Set([
  "STATUS",
].map(normalizeHeader));
const masterlistRecordStatusColumnIndex = 42;
const masterlistStatusOptions = new Set([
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
]);
const masterlistRecordStatusOptions = new Set(["ACTIVE", "SEPARATED"]);
const leaveMonitoringHeaders = [
  "NO",
  "EMPCODE",
  "FULLNAME",
  "SECTION BLDG",
  "POSITION",
  "LEAVE TYPE",
  "RELIEVER BY",
  "IF OTHER LEAVE PLEASE SPECIFY",
  "DATE FILED",
  "LEAVE START",
  "LEAVE END",
  "NO OF DAYS",
  "APPROVE BY (INT)",
  "STATUS",
  "REMARKS",
];
const leaveMonitoringEditableFields = new Set(
  leaveMonitoringHeaders
    .filter((header) => !["NO", "NO OF DAYS"].includes(header))
    .map(normalizeHeader),
);
const leaveMonitoringAdminFields = new Set(
  ["APPROVE BY (INT)", "STATUS"].map(normalizeHeader),
);
const leaveMonitoringStatusOptions = new Set([
  "APPROVED",
  "PENDING",
  "DISAPPROVED",
  "CANCELLED",
]);
const leaveMonitoringLeaveTypes = [
  "VACATION LEAVE (VL)",
  "SICK LEAVE (SL)",
  "PATERNITY LEAVE (PL)",
  "EMERGENCY LEAVE (EL)",
  "FUNERAL LEAVE (FL)",
  "MATERNITY LEAVE (ML)",
  "OTHER LEAVE (OL)",
];
const leaveMonitoringApprovers = [
  "MS. JANETTE",
  "MR. JANDEL",
  "MS. TERE",
  "MS. CECILLE",
];
const dashboardDropdownFields: Record<string, Set<string>> = {
  attendance: new Set(["shift", "attendancecategory"]),
  manning: new Set([
    "status",
    "posting",
    "areaassignmentsection",
    "position",
    "empstatus",
    "sex",
    "civilstat",
  ]),
  masterlist: new Set([
    "area",
    "areaassignmentsection",
    "areaassignment",
    "section",
    "position",
    "empstatus",
    "employeestatus",
    "EMPLOYMENT STATUS",
    "STATUS",
  ]),
  dashboard1: new Set(["statusremarks"]),
  dashboard2: new Set(["statusidr", "transfertoidr"]),
  dashboard3: new Set([
    "typeofleave",
    "withinformtocoordinator",
    "withleaveform",
    "transfertoidr",
  ]),
  dashboard5: new Set(["area", "position", "violation"]),
  leavemonitoring: new Set(["leavetype", "approvebyint"]),
};
const updateFields = new Set(["status", "lastday", "coorremarks"]);
const tardinessEditableFields = new Set([
  "week",
  "timein",
  "lateperminute",
  "label",
  "statusidr",
  "transfertoidr",
]);
const tardinessEntryFields = new Set([
  "week",
  "date",
  "empcode",
  "fullname",
  "sectionbldg",
  "position",
  "timein",
  "lateperminute",
  "label",
  "statusidr",
  "transfertoidr",
]);
const idrEntryColumnAliases: Record<string, string[]> = {
  emploc: [
    "EMPLOC",
    "EMP LOC",
    "EMPLOYEE LOCATION",
    "EMPCODE",
    "EMP CODE",
    "EMPLOYEE CODE",
  ],
  fullname: ["FULL NAME", "FULLNAME", "EMPLOYEE NAME", "NAME"],
  area: [
    "AREA",
    "AREA ASSIGNMENT",
    "AREA ASSIGNMENT/SECTION",
    "SECTION",
    "SECTION-BLDG",
    "SECTION/BLDG",
  ],
  position: ["POSITION"],
  offensedate: ["OFFENSE/INCIDENT DATE", "OFFENSE DATE", "INCIDENT DATE"],
  month: ["MONTH"],
  noofinfractioncommitted: [
    "NO. OF INFRACTION COMMITTED",
    "NO OF INFRACTION COMMITTED",
    "NO. OF INFRACTIONS COMMITTED",
    "NUMBER OF INFRACTIONS COMMITTED",
  ],
  articleviolation: ["ARTICLE VIOLATION"],
  infractions: ["INFRACTIONS"],
  casedetail: ["CASE DETAIL"],
  casesubdetail: ["CASE SUB DETAIL", "CASE SUB-DETAIL", "CASE SUBDETAIL"],
  disciplinaryaction: ["DISCIPLINARY ACTION"],
  datenoticeexplainissued: [
    "DATE NOTICE TO EXPLAIN (NTE) ISSUED",
    "DATE NOTICE TO EXPLAIN NTE ISSUED",
    "DATE OF NOTICE TO EXPLAIN ISSUED",
    "DATE NTE ISSUED",
  ],
  dateofnoticedecision: [
    "DATE OF NOTICE OF DECISION",
    "DATE NOTICE OF DECISION",
  ],
  sectionheadapproveddateofsuspension: [
    "SECTION HEAD APPROVED DATE OF SUSPENSION",
    "SECTION HEAD APPROVED SUSPENSION DATE",
  ],
  status: ["STATUS"],
  remarks: ["REMARKS"],
};
const idrEntryFields = new Set(
  Object.keys(idrEntryColumnAliases),
);
const idrEditableFields = new Set(["status", "remarks"]);
const idrEditableValues: Record<string, Set<string>> = {
  status: new Set(["OPEN", "CLOSED"]),
  remarks: new Set(["SERVED/CLOSED", "ON GOING", "PENDING", "RESIGNED"]),
};
const absentEntryFields = new Set([
  "week",
  "date",
  "empcode",
  "fullname",
  "sectionbldg",
  "position",
  "relievers",
  "specificreasonofabsent",
  "typeofleave",
  "withinformtocoordinator",
  "withleaveform",
  "remarks",
  "transfertoidr",
]);
const absentSupplementalFields = new Set([
  "relievers",
  "specificreasonofabsent",
  "typeofleave",
  "withinformtocoordinator",
  "withleaveform",
  "remarks",
  "transfertoidr",
]);
const absentTextFields = new Set([
  "relievers",
  "specificreasonofabsent",
  "remarks",
]);
const monitoringFieldValues: Record<string, Set<string>> = {
  statusidr: new Set(["", "TRANSFER"]),
  transfertoidr: new Set(["", "YES", "NO"]),
  typeofleave: new Set([
    "",
    "EMERGENCY LEAVE",
    "PERSONAL LEAVE/AUTHORIZED",
    "SICK LEAVE",
    "OTHER/SUSPENDED",
    "PENDING/REPEAT APE",
  ]),
  withinformtocoordinator: new Set(["", "YES", "NO"]),
  withleaveform: new Set(["", "YES", "NO"]),
};
const tardinessColumnAliases: Record<string, string[]> = {
  empcode: ["EMPCODE", "EMPLOYEE CODE", "EMP CODE"],
  week: ["WEEK"],
  timein: ["TIME IN"],
  lateperminute: ["LATE PER MINUTE"],
  label: ["LABEL"],
  occurrence: ["OCCURRENCE", "OCCURENCE", "OCURRENCE"],
  statusidr: ["STATUS / IDR", "STATUS IDR"],
  transfertoidr: ["TRANSFER TO IDR"],
  laterange: ["LATE RANGE"],
};
const tardinessEntryColumnAliases: Record<string, string[]> = {
  month: ["MONTH"],
  week: ["WEEK"],
  date: ["DATE"],
  empcode: ["EMPCODE", "EMPLOYEE CODE", "EMP CODE"],
  fullname: ["FULLNAME", "FULL NAME", "EMPLOYEE NAME", "NAME"],
  sectionbldg: [
    "SECTION BLDG",
    "SECTION/BLDG",
    "AREA ASSIGNMENT/SECTION",
  ],
  position: ["POSITION"],
  timein: ["TIME IN"],
  lateperminute: ["LATE PER MINUTE"],
  label: ["LABEL"],
  occurrence: ["OCCURRENCE", "OCCURENCE", "OCURRENCE"],
  statusidr: ["STATUS / IDR", "STATUS IDR"],
  transfertoidr: ["TRANSFER TO IDR"],
  laterange: ["LATE RANGE"],
};
const absentEntryColumnAliases: Record<string, string[]> = {
  month: ["MONTH"],
  week: ["WEEK"],
  date: ["DATE"],
  empcode: ["EMPCODE", "EMPLOYEE CODE", "EMP CODE"],
  fullname: ["FULLNAME", "FULL NAME", "EMPLOYEE NAME", "NAME"],
  sectionbldg: [
    "SECTION BLDG",
    "SECTION/BLDG",
    "SECTION-BLDG",
    "AREA ASSIGNMENT/SECTION",
  ],
  position: ["POSITION"],
  relievers: ["RELIEVERS"],
  specificreasonofabsent: ["SPECIFIC REASON OF ABSENT"],
  typeofleave: ["TYPE OF LEAVE"],
  withinformtocoordinator: ["WITH INFORM TO COOR", "WITH INFORM TO COORDINATOR"],
  withleaveform: ["WITH LEAVE FORM", "WITH LEAVE FORM YES OR NO"],
  occurrence: ["OCCURRENCE", "OCCURENCE", "OCURRENCE"],
  remarks: ["REMARKS"],
  transfertoidr: ["TRANSFER TO IDR", "TRANSFER TO IDR YES OR NO"],
};
const tardinessLateRanges: Record<string, string> = {
  "0": "1-10",
  "1": "11-20",
  "2": "21-30",
  "3": "31-40",
  "4": "41-50",
  "5": "51-60",
  "6": "60 ONWARDS",
};
const tardinessMonthNames = [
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
const attendanceCellCategories = new Set([
  "√",
  "AB",
  "LV",
  "SPD",
  "NON OPS",
  "UA",
  "SL",
  "EL",
  "NS",
  "RDOD",
]);
const momEditableHeaders = [
  "DATE/WEEK",
  "CONCERN",
  "ACTION",
  "RESPONSIBLE",
  "DATE OF IMPLEMENTATION",
  "STATUS REMARKS",
];
const momStatusOptions = ["PENDING", "ONGOING", "DONE"];
const momRowFields = [
  "dateWeek",
  "concern",
  "action",
  "responsible",
  "dateOfImplementation",
  "statusRemarks",
];

function sheetRange(sheetName: string, suffix: string): string {
  return `${
    encodeURIComponent(`'${sheetName.replace(/'/g, "''")}'!${suffix}`)
  }`;
}

function normalizeHeader(value: unknown): string {
  return String(value ?? "").toLowerCase().replace(/[^a-z0-9]/g, "");
}

function validateManningSummary(
  value: unknown,
): Record<string, Record<string, string>> {
  if (!value || typeof value !== "object" || Array.isArray(value)) {
    throw new HttpError(400, "The shared Manning summary must be an object.");
  }
  const entries = Object.entries(value as Record<string, unknown>);
  if (entries.length > 100) {
    throw new HttpError(400, "The shared Manning summary has too many sections.");
  }
  const allowedFields = new Set(["1", "2", "3", "4", "6"]);
  const numberFields = new Set(["3", "4"]);
  const summary: Record<string, Record<string, string>> = {};
  for (const [section, rawFields] of entries) {
    if (
      !section || section.length > 120 || normalizeHeader(section) !== section ||
      !rawFields || typeof rawFields !== "object" || Array.isArray(rawFields)
    ) {
      throw new HttpError(
        400,
        "The shared Manning summary contains an invalid section.",
      );
    }
    const fields: Record<string, string> = {};
    for (const [field, rawValue] of Object.entries(
      rawFields as Record<string, unknown>,
    )) {
      if (
        !allowedFields.has(field) || typeof rawValue !== "string" ||
        rawValue.length > 200
      ) {
        throw new HttpError(
          400,
          "The shared Manning summary contains an invalid field.",
        );
      }
      const fieldValue = rawValue.trim();
      if (numberFields.has(field) && fieldValue) {
        const quantity = Number(fieldValue.replace(/,/g, ""));
        if (!Number.isFinite(quantity) || quantity < 0) {
          throw new HttpError(400, "Required quantities must be non-negative numbers.");
        }
      }
      if (numberFields.has(field)) {
        fields[field] = fieldValue
          ? String(Number(fieldValue.replace(/,/g, "")))
          : "";
      } else {
        fields[field] = fieldValue.toUpperCase();
      }
    }
    summary[section] = fields;
  }
  return summary;
}

async function getDashboardDropdownOptions(
  category: string,
  spreadsheetId: string,
): Promise<DashboardDropdownOptions> {
  const { data, error } = await adminClient
    .from("dashboard_dropdown_options")
    .select("field, option_value, is_deleted")
    .eq("category", category)
    .eq("spreadsheet_id", spreadsheetId)
    .order("option_value");
  if (error) {
    throw new HttpError(500, "Could not load shared dropdown options.");
  }
  const options: Record<string, string[]> = {};
  const hiddenOptions: Record<string, string[]> = {};
  for (const row of data || []) {
    const field = normalizeHeader(row.field);
    const target = row.is_deleted ? hiddenOptions : options;
    if (!target[field]) target[field] = [];
    target[field].push(String(row.option_value));
  }
  return { options, hiddenOptions };
}

function getActiveDropdownValues(
  field: string,
  defaults: string[],
  dropdownOptions: DashboardDropdownOptions,
): string[] {
  const hidden = new Set(
    (dropdownOptions.hiddenOptions[field] || []).map((value) =>
      value.trim().toUpperCase()
    ),
  );
  return [
    ...new Set([
      ...defaults,
      ...(dropdownOptions.options[field] || []),
    ].filter((value) => !hidden.has(value.trim().toUpperCase()))),
  ];
}

async function addDashboardDropdownOption(
  category: string,
  spreadsheetId: string,
  field: string,
  value: string,
): Promise<void> {
  const optionKey = value.trim().replace(/\s+/g, " ").toUpperCase();
  const { error } = await adminClient
    .from("dashboard_dropdown_options")
    .upsert({
      category,
      spreadsheet_id: spreadsheetId,
      field,
      option_key: optionKey,
      option_value: optionKey,
      is_deleted: false,
    }, {
      onConflict: "category,spreadsheet_id,field,option_key",
    });
  if (error) {
    throw new HttpError(500, "Could not save the shared dropdown option.");
  }
}

async function hideDashboardDropdownOption(
  category: string,
  spreadsheetId: string,
  field: string,
  value: string,
): Promise<void> {
  const optionKey = value.trim().replace(/\s+/g, " ").toUpperCase();
  const { error } = await adminClient
    .from("dashboard_dropdown_options")
    .upsert({
      category,
      spreadsheet_id: spreadsheetId,
      field,
      option_key: optionKey,
      option_value: optionKey,
      is_deleted: true,
    }, {
      onConflict: "category,spreadsheet_id,field,option_key",
    });
  if (error) {
    throw new HttpError(500, "Could not delete the shared dropdown option.");
  }
}

function normalizeEditableHeader(value: unknown): string {
  const header = normalizeHeader(value);
  if (header === "employeecode") return "empcode";
  if (header === "postingnonposting") return "posting";
  if (["area", "areaassignment", "section"].includes(header)) {
    return "areaassignmentsection";
  }
  if (["employeename", "name"].includes(header)) return "fullname";
  if (["dateofhire", "hiringdate"].includes(header)) return "datehired";
  if (["employeestatus", "employmentstatus"].includes(header)) {
    return "empstatus";
  }
  return header;
}

function findMomHeaderIndexes(row: unknown[]): number[] | null {
  const indexes = momEditableHeaders.map((expectedHeader) => {
    const matches = row.flatMap((header, index) =>
      normalizeHeader(header) === normalizeHeader(expectedHeader) ? [index] : []
    );
    return matches.length === 1 ? matches[0] : -1;
  });
  return indexes.every((index) => index >= 0) ? indexes : null;
}

function isMomHeaderRow(row: unknown[], headerIndexes: number[]): boolean {
  return momEditableHeaders.every((header, index) =>
    normalizeHeader(row[headerIndexes[index]]) === normalizeHeader(header)
  );
}

function isMomCurrentMeetingMarkerRow(
  row: unknown[],
  headerIndexes: number[],
): boolean {
  return isMomHeaderRow(row, headerIndexes) ||
    String(row[headerIndexes[0]] ?? "") === " " &&
      headerIndexes.slice(1).every((index) =>
        !String(row[index] ?? "").trim()
      );
}

function getMomDateKey(value: unknown): string {
  if (typeof value !== "string") return "";
  const text = value.trim();
  const monthNames = [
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
  const monthNumber = (name: string) =>
    monthNames.findIndex((monthName) =>
      monthName.startsWith(name.slice(0, 3).toUpperCase())
    ) + 1;
  const monthPattern =
    "January|February|March|April|May|June|July|August|September|October|November|December|Jan|Feb|Mar|Apr|Jun|Jul|Aug|Sep|Oct|Nov|Dec";
  let year = 0;
  let month = 0;
  let day = 0;
  let match = new RegExp(
    `\\b(${monthPattern})\\s+(\\d{1,2}),?\\s+(\\d{4})\\b`,
    "i",
  ).exec(text);
  if (match) {
    month = monthNumber(match[1]);
    day = Number(match[2]);
    year = Number(match[3]);
  } else {
    match = new RegExp(
      `\\b(\\d{1,2})\\s+(${monthPattern})\\s+(\\d{4})\\b`,
      "i",
    ).exec(text);
    if (match) {
      day = Number(match[1]);
      month = monthNumber(match[2]);
      year = Number(match[3]);
    } else {
      match = /\b(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})\b/.exec(text);
      if (match) {
        year = Number(match[1]);
        month = Number(match[2]);
        day = Number(match[3]);
      } else {
        match = /\b(\d{1,2})[/. -](\d{1,2})[/. -](\d{4})\b/.exec(text);
        if (!match) return "";
        month = Number(match[1]);
        day = Number(match[2]);
        year = Number(match[3]);
      }
    }
  }
  if (year < 1000 || year > 9999) return "";
  const timestamp = Date.UTC(year, month - 1, day);
  const date = new Date(timestamp);
  if (
    date.getUTCFullYear() !== year ||
    date.getUTCMonth() !== month - 1 ||
    date.getUTCDate() !== day
  ) return "";
  return date.toISOString().slice(0, 10);
}

function getMomTable(values: unknown[][]): {
  headerRowNumber: number;
  headerColumnIndexes: number[];
} {
  for (let index = 0; index < Math.min(values.length, 50); index++) {
    const indexes = findMomHeaderIndexes(values[index] || []);
    if (indexes) return { headerRowNumber: index + 1, headerColumnIndexes: indexes };
  }
  throw new HttpError(
    400,
    "The M.O.M sheet must contain DATE/WEEK, CONCERN, ACTION, RESPONSIBLE, DATE OF IMPLEMENTATION, and STATUS REMARKS headers.",
  );
}

function parseMomRows(
  value: unknown,
  customStatusOptions: string[] = [],
  hiddenStatusOptions: string[] = [],
): MomRow[] {
  if (!Array.isArray(value) || value.length < 1 || value.length > 100) {
    throw new HttpError(400, "Add between 1 and 100 M.O.M rows at a time.");
  }
  return value.map((entry) => {
    if (!entry || typeof entry !== "object" || Array.isArray(entry)) {
      throw new HttpError(400, "Each M.O.M row must contain the six editable fields.");
    }
    const row = entry as Record<string, unknown>;
    if (
      Object.keys(row).length !== momRowFields.length ||
      momRowFields.some((field) => !Object.prototype.hasOwnProperty.call(row, field))
    ) {
      throw new HttpError(400, "Each M.O.M row must contain only the six editable fields.");
    }
    const parsed: MomRow = {
      dateWeek: "",
      concern: "",
      action: "",
      responsible: "",
      dateOfImplementation: "",
      statusRemarks: "",
    };
    for (const field of momRowFields) {
      const fieldValue = row[field];
      if (typeof fieldValue !== "string" || fieldValue.length > 5000) {
        throw new HttpError(400, "M.O.M cell values must be text up to 5000 characters.");
      }
      if (field === "statusRemarks" && fieldValue) {
        const status = [
          ...momStatusOptions,
          ...customStatusOptions,
        ].find((option) =>
          option === fieldValue.toUpperCase() &&
          !hiddenStatusOptions.includes(option)
        );
        if (!status) {
          throw new HttpError(400, "Choose Pending, Ongoing, or Done for STATUS REMARKS.");
        }
        parsed.statusRemarks = status;
      } else {
        if (field === "dateWeek") parsed.dateWeek = fieldValue.toUpperCase();
        else if (field === "concern") parsed.concern = fieldValue.toUpperCase();
        else if (field === "action") parsed.action = fieldValue.toUpperCase();
        else if (field === "responsible") parsed.responsible = fieldValue.toUpperCase();
        else if (field === "dateOfImplementation") {
          if (fieldValue) {
            googleDateSerial(
              fieldValue,
              "Enter a valid DATE OF IMPLEMENTATION.",
            );
          }
          parsed.dateOfImplementation = fieldValue.toUpperCase();
        }
      }
    }
    if (!momRowFields.some((field) => String(row[field]).trim())) {
      throw new HttpError(400, "Each M.O.M row must contain at least one value.");
    }
    return parsed;
  });
}

function requireEmployeeCode(value: unknown): string {
  if (typeof value !== "string") {
    throw new HttpError(400, "Enter an employee code.");
  }
  const empCode = value.trim().toUpperCase();
  if (!empCode || empCode.length > 100) {
    throw new HttpError(400, "Employee code is required and must be at most 100 characters.");
  }
  return empCode;
}

function parseChanges(
  value: unknown,
  allowedFields: Set<string>,
  customOptions: Record<string, string[]> = {},
  hiddenOptions: Record<string, string[]> = {},
): EditableChange[] {
  if (!Array.isArray(value) || value.length > allowedFields.size) {
    throw new HttpError(400, "Choose valid editable fields.");
  }
  const seenFields = new Set<string>();
  return value.map((entry) => {
    if (!entry || typeof entry !== "object" || Array.isArray(entry)) {
      throw new HttpError(400, "Each change must contain a field and text value.");
    }
    const change = entry as { field?: unknown; value?: unknown };
    const field = normalizeHeader(change.field);
    if (!allowedFields.has(field) || seenFields.has(field)) {
      throw new HttpError(400, "Choose each editable field only once.");
    }
    if (typeof change.value !== "string" || change.value.length > 5000) {
      throw new HttpError(400, "Field values must be text up to 5000 characters.");
    }
    const normalizedValue = change.value.toUpperCase();
    const allowedValues = monitoringFieldValues[field];
    const hiddenValues = hiddenOptions[field] || [];
    if (
      allowedValues && !allowedValues.has(normalizedValue) &&
      !customOptions[field]?.includes(normalizedValue)
    ) {
      throw new HttpError(
        400,
        field === "statusidr"
          ? "Choose Transfer or leave Status / IDR empty."
          : field === "transfertoidr"
          ? "Choose Yes or No for Transfer to IDR."
          : field === "withinformtocoordinator"
          ? "Choose Yes or No for With Inform to Coor."
          : field === "withleaveform"
          ? "Choose Yes or No for With Leave Form."
          : "Choose a valid Type of Leave option.",
      );
    }
    if (hiddenValues.includes(normalizedValue)) {
      throw new HttpError(400, "Choose an option that is still available.");
    }
    seenFields.add(field);
    return {
      field,
      value: ["leavetype", "approvebyint"].includes(field)
        ? change.value.trim()
        : normalizedValue,
    };
  });
}

function findTardinessHeader(
  values: unknown[][],
  columnAliases: Record<string, string[]> = tardinessColumnAliases,
): {
  headerRowNumber: number;
  columnIndexes: Record<string, number>;
} {
  for (let rowIndex = 0; rowIndex < Math.min(values.length, 50); rowIndex++) {
    const row = values[rowIndex] || [];
    const columnIndexes: Record<string, number> = {};
    let hasAllColumns = true;
    for (const [field, aliases] of Object.entries(columnAliases)) {
      const normalizedAliases = new Set(aliases.map(normalizeHeader));
      const matches = row.flatMap((header, index) =>
        normalizedAliases.has(normalizeHeader(header)) ? [index] : []
      );
      if (matches.length !== 1) {
        hasAllColumns = false;
        break;
      }
      columnIndexes[field] = matches[0];
    }
    if (hasAllColumns) {
      return { headerRowNumber: rowIndex + 1, columnIndexes };
    }
  }
  throw new HttpError(
    400,
    `The monitoring sheet needs unique ${
      Object.values(columnAliases).map((aliases) => aliases[0]).join(", ")
    } columns.`,
  );
}

function getAbsentMonitoringSpreadsheetId(): string {
  const spreadsheetId = Deno.env.get("ABSENT_MONITORING_SPREADSHEET_ID")?.trim();
  if (!spreadsheetId) {
    throw new HttpError(
      500,
      "The Absent Monitoring destination spreadsheet is not configured.",
    );
  }
  return spreadsheetId;
}

function findAbsentMonitoringCoreHeader(values: unknown[][]): {
  headerRowNumber: number;
  header: unknown[];
} {
  for (let rowIndex = 0; rowIndex < Math.min(values.length, 50); rowIndex++) {
    const header = values[rowIndex] || [];
    const hasCoreFields = absentMonitoringCoreFields.every((field) => {
      const aliases = new Set(absentEntryColumnAliases[field].map(normalizeHeader));
      return header.filter((value) => aliases.has(normalizeHeader(value))).length === 1;
    });
    if (hasCoreFields) return { headerRowNumber: rowIndex + 1, header };
  }
  throw new HttpError(
    400,
    `The ${absentMonitoringSheetName} tab must contain unique ${
      absentMonitoringCoreFields.map((field) =>
        absentMonitoringHeaderLabels[field]
      ).join(", ")
    } headers.`,
  );
}

function absentDetailsKey(employeeCode: string, date: string): string {
  return JSON.stringify([employeeCode.trim().toUpperCase(), date]);
}

async function loadAbsentDetailSidecar(
  sourceSpreadsheetId: string,
): Promise<Map<string, Record<string, string>>> {
  const pageSize = 1000;
  const details = new Map<string, Record<string, string>>();
  for (let offset = 0;; offset += pageSize) {
    const { data, error } = await adminClient
      .from("absent_monitoring_details")
      .select("employee_code, absence_date, field, value")
      .eq("source_spreadsheet_id", sourceSpreadsheetId)
      .order("absence_date")
      .range(offset, offset + pageSize - 1);
    if (error) {
      console.error("Could not load saved absent details:", error);
      throw new HttpError(500, "Could not load saved Absent Monitoring details.");
    }
    for (const record of data || []) {
      const employeeCode = String(record.employee_code ?? "");
      const date = String(record.absence_date ?? "");
      const key = absentDetailsKey(employeeCode, date);
      const values = details.get(key) || {};
      values[String(record.field ?? "")] = String(record.value ?? "");
      details.set(key, values);
    }
    if (!data || data.length < pageSize) break;
  }
  return details;
}

async function saveAbsentDetailSidecar(
  sourceSpreadsheetId: string,
  userId: string,
  records: Array<{
    employeeCode: string;
    date: string;
    values: Record<string, string>;
  }>,
): Promise<void> {
  const rows = records.flatMap((record) =>
    [...absentSupplementalFields].map((field) => ({
      source_spreadsheet_id: sourceSpreadsheetId,
      employee_code: record.employeeCode.trim().toUpperCase(),
      absence_date: record.date,
      field,
      value: String(record.values[field] ?? ""),
      updated_by: userId,
      updated_at: new Date().toISOString(),
    }))
  );
  for (let startIndex = 0; startIndex < rows.length; startIndex += 500) {
    const { error } = await adminClient
      .from("absent_monitoring_details")
      .upsert(rows.slice(startIndex, startIndex + 500), {
        onConflict: "source_spreadsheet_id,employee_code,absence_date,field",
      });
    if (error) {
      console.error("Could not preserve absent detail values:", error);
      throw new HttpError(500, "Could not preserve saved Absent Monitoring details.");
    }
  }
}

async function loadAbsentMonitoringSheet(): Promise<{
  spreadsheetId: string;
  sheetId: number;
  rowCount: number;
  columnCount: number;
  values: unknown[][];
}> {
  const spreadsheetId = getAbsentMonitoringSpreadsheetId();
  const metadata = await getDashboardSpreadsheet(spreadsheetId);
  const sheet = metadata.sheets?.find((item) =>
    item.properties?.title === absentMonitoringSheetName
  )?.properties;
  if (
    !sheet || typeof sheet.sheetId !== "number" ||
    typeof sheet.gridProperties?.rowCount !== "number" ||
    typeof sheet.gridProperties?.columnCount !== "number"
  ) {
    throw new HttpError(
      404,
      `Could not find the "${absentMonitoringSheetName}" tab in the configured spreadsheet.`,
    );
  }
  const result = await googleApi(
    `spreadsheets/${encodeURIComponent(spreadsheetId)}/values/${
      sheetRange(
        absentMonitoringSheetName,
        `A1:${spreadsheetColumnName(sheet.gridProperties.columnCount - 1)}${sheet.gridProperties.rowCount}`,
      )
    }`,
  );
  return {
    spreadsheetId,
    sheetId: sheet.sheetId,
    rowCount: sheet.gridProperties.rowCount,
    columnCount: sheet.gridProperties.columnCount,
    values: Array.isArray(result.values) ? result.values as unknown[][] : [],
  };
}

async function syncAbsentMonitoringSpreadsheet(
  sourceSpreadsheetId: string,
  userId: string,
  rawRows: unknown,
): Promise<{ records: Array<{ employeeCode: string; date: string; values: Record<string, string> }> }> {
  if (!Array.isArray(rawRows) || rawRows.length > maxAbsentMonitoringRows) {
    throw new HttpError(
      413,
      `The Absent Monitoring sync cannot contain more than ${maxAbsentMonitoringRows} rows.`,
    );
  }
  const sourceFieldIndexes: Record<string, number> = {
    month: 0,
    week: 1,
    date: 2,
    empcode: 3,
    fullname: 4,
    sectionbldg: 5,
    position: 6,
    occurrence: 7,
  };
  const incomingRows = new Map<
    string,
    { employeeCode: string; date: string; values: string[] }
  >();
  let totalCharacters = 0;
  for (let rowIndex = 0; rowIndex < rawRows.length; rowIndex++) {
    const rawRow = rawRows[rowIndex];
    if (!Array.isArray(rawRow) || rawRow.length !== 8) {
      throw new HttpError(
        400,
        `Absent record ${rowIndex + 1} has an invalid number of columns.`,
      );
    }
    const values = rawRow.map((value) => {
      if (
        value !== null && value !== undefined &&
        typeof value !== "string" && typeof value !== "number"
      ) {
        throw new HttpError(
          400,
          `Absent record ${rowIndex + 1} contains an invalid cell value.`,
        );
      }
      const text = String(value ?? "").trim();
      if (text.length > 5000) {
        throw new HttpError(
          400,
          `Absent record ${rowIndex + 1} contains a cell longer than 5,000 characters.`,
        );
      }
      totalCharacters += text.length;
      if (totalCharacters > 2_000_000) {
        throw new HttpError(413, "The Absent Monitoring sync data is too large.");
      }
      return text;
    });
    const date = values[sourceFieldIndexes.date];
    const dateSerial = googleDateSerial(
      date,
      `Absent record ${rowIndex + 1} has an invalid date.`,
    );
    const monthName = tardinessMonthNames[Number(date.slice(5, 7)) - 1];
    const week = Number(values[sourceFieldIndexes.week]);
    const occurrence = Number(values[sourceFieldIndexes.occurrence]);
    if (
      normalizeHeader(values[sourceFieldIndexes.month]) !==
        normalizeHeader(monthName) ||
      !Number.isInteger(week) || week < 1 || week > 53 ||
      !Number.isInteger(occurrence) || occurrence < 1
    ) {
      throw new HttpError(
        400,
        `Absent record ${rowIndex + 1} has invalid month, week, or occurrence values.`,
      );
    }
    values[sourceFieldIndexes.empcode] = requireEmployeeCode(
      values[sourceFieldIndexes.empcode],
    );
    const key = absentDetailsKey(
      values[sourceFieldIndexes.empcode],
      date,
    );
    if (incomingRows.has(key)) {
      throw new HttpError(
        409,
        `Duplicate Absent record for EMPCODE ${values[sourceFieldIndexes.empcode]} on ${date}.`,
      );
    }
    incomingRows.set(key, {
      employeeCode: values[sourceFieldIndexes.empcode],
      date,
      values,
    });
    if (!Number.isFinite(dateSerial)) {
      throw new HttpError(400, `Absent record ${rowIndex + 1} has an invalid date.`);
    }
  }

  const [sheet, sidecar] = await Promise.all([
    loadAbsentMonitoringSheet(),
    loadAbsentDetailSidecar(sourceSpreadsheetId),
  ]);
  const hasSheetContent = sheet.values.some((row) =>
    row.some((value) => String(value ?? "").trim())
  );
  let headerRowNumber = 1;
  let headerRow: unknown[] = [];
  let columnIndexes: Record<string, number> = {};
  if (hasSheetContent) {
    const header = findAbsentMonitoringCoreHeader(sheet.values);
    headerRowNumber = header.headerRowNumber;
    headerRow = header.header;
  }

  let nextColumnIndex = headerRow.reduce(
    (lastIndex, value, index) =>
      String(value ?? "").trim() ? index + 1 : lastIndex,
    0,
  );
  const missingHeaders: Array<{ field: string; index: number }> = [];
  for (const field of absentMonitoringFields) {
    const aliases = new Set(absentEntryColumnAliases[field].map(normalizeHeader));
    const matches = headerRow.flatMap((value, index) =>
      aliases.has(normalizeHeader(value)) ? [index] : []
    );
    if (matches.length > 1) {
      throw new HttpError(
        409,
        `The ${absentMonitoringSheetName} tab has duplicate ${absentMonitoringHeaderLabels[field]} columns.`,
      );
    }
    if (matches.length === 1) {
      columnIndexes[field] = matches[0];
    } else if (absentMonitoringCoreFields.includes(field)) {
      throw new HttpError(
        400,
        `The ${absentMonitoringSheetName} tab is missing its ${absentMonitoringHeaderLabels[field]} header.`,
      );
    } else {
      columnIndexes[field] = nextColumnIndex;
      missingHeaders.push({ field, index: nextColumnIndex });
      nextColumnIndex += 1;
    }
  }

  const existingRows = new Map<
    string,
    { rowIndex: number; details: Record<string, string> }
  >();
  const removedRows: number[] = [];
  const rowsToPreserve: Array<{
    employeeCode: string;
    date: string;
    values: Record<string, string>;
  }> = [];
  for (
    let rowIndex = headerRowNumber;
    rowIndex < sheet.values.length;
    rowIndex++
  ) {
    const row = sheet.values[rowIndex] || [];
    const hasRowData = row.some((value) => String(value ?? "").trim());
    if (!hasRowData) {
      removedRows.push(rowIndex);
      continue;
    }
    const employeeCode = String(row[columnIndexes.empcode] ?? "").trim()
      .toUpperCase();
    const dateSerial = attendanceHeaderDateSerial(row[columnIndexes.date]);
    const date = dateSerial === null ? null : googleDateIso(dateSerial);
    if (!employeeCode || !date) {
      throw new HttpError(
        409,
        `The ${absentMonitoringSheetName} tab contains a data row without a valid EMPCODE and DATE; sync stopped to avoid deleting unrelated data.`,
      );
    }
    const key = absentDetailsKey(employeeCode, date);
    if (existingRows.has(key)) {
      throw new HttpError(
        409,
        `The ${absentMonitoringSheetName} tab contains duplicate rows for EMPCODE ${employeeCode} on ${date}.`,
      );
    }
    const details = Object.fromEntries(
      [...absentSupplementalFields].map((field) => [
        field,
        String(row[columnIndexes[field]] ?? "").trim(),
      ]),
    );
    if (incomingRows.has(key)) {
      existingRows.set(key, { rowIndex, details });
    } else {
      removedRows.push(rowIndex);
      rowsToPreserve.push({ employeeCode, date, values: details });
    }
  }

  if (rowsToPreserve.length) {
    await saveAbsentDetailSidecar(
      sourceSpreadsheetId,
      userId,
      rowsToPreserve,
    );
  }

  const liveExistingRows = [...existingRows.entries()]
    .filter(([key]) => incomingRows.has(key))
    .sort((first, second) =>
      first[1].rowIndex - second[1].rowIndex
    );
  const finalRows: Array<{
    employeeCode: string;
    date: string;
    values: string[];
    details: Record<string, string>;
  }> = liveExistingRows.map(([key, existing]) => {
    const incoming = incomingRows.get(key)!;
    return { ...incoming, details: existing.details };
  });
  incomingRows.forEach((incoming, key) => {
    if (existingRows.has(key)) return;
    finalRows.push({
      ...incoming,
      details: sidecar.get(key) || {},
    });
  });

  const requests: Record<string, unknown>[] = [];
  if (nextColumnIndex > sheet.columnCount) {
    requests.push({
      appendDimension: {
        sheetId: sheet.sheetId,
        dimension: "COLUMNS",
        length: nextColumnIndex - sheet.columnCount,
      },
    });
  }
  const requiredRowCount = headerRowNumber + finalRows.length;
  const rowCountAfterDeletes = sheet.rowCount - removedRows.length;
  if (requiredRowCount > rowCountAfterDeletes) {
    requests.push({
      appendDimension: {
        sheetId: sheet.sheetId,
        dimension: "ROWS",
        length: requiredRowCount - rowCountAfterDeletes,
      },
    });
  }
  if (!hasSheetContent) {
    headerRow = [];
    headerRowNumber = 1;
  }
  for (const { field, index } of missingHeaders) {
    requests.push({
      updateCells: {
        range: {
          sheetId: sheet.sheetId,
          startRowIndex: headerRowNumber - 1,
          endRowIndex: headerRowNumber,
          startColumnIndex: index,
          endColumnIndex: index + 1,
        },
        rows: [{
          values: [{
            userEnteredValue: {
              stringValue: absentMonitoringHeaderLabels[field],
            },
          }],
        }],
        fields: "userEnteredValue",
      },
    });
  }
  const removedRowIndexes = [...new Set(removedRows)].sort((a, b) => a - b);
  const deleteRanges: Array<{ startIndex: number; endIndex: number }> = [];
  removedRowIndexes.forEach((rowIndex) => {
    const previous = deleteRanges[deleteRanges.length - 1];
    if (previous && previous.endIndex === rowIndex) {
      previous.endIndex += 1;
    } else {
      deleteRanges.push({ startIndex: rowIndex, endIndex: rowIndex + 1 });
    }
  });
  deleteRanges.reverse().forEach(({ startIndex, endIndex }) => {
    requests.push({
      deleteDimension: {
        range: {
          sheetId: sheet.sheetId,
          dimension: "ROWS",
          startIndex,
          endIndex,
        },
      },
    });
  });

  if (finalRows.length) {
    for (const field of absentMonitoringFields) {
      const sourceIndex = sourceFieldIndexes[field];
      requests.push({
        updateCells: {
          range: {
            sheetId: sheet.sheetId,
            startRowIndex: headerRowNumber,
            endRowIndex: headerRowNumber + finalRows.length,
            startColumnIndex: columnIndexes[field],
            endColumnIndex: columnIndexes[field] + 1,
          },
          rows: finalRows.map((record) => {
            if (sourceIndex !== undefined) {
              return {
                values: [{
                  userEnteredValue: field === "date"
                    ? { numberValue: googleDateSerial(record.date) }
                    : { stringValue: record.values[sourceIndex] || "" },
                }],
              };
            }
            return {
              values: [{
                userEnteredValue: {
                  stringValue: record.details[field] || "",
                },
              }],
            };
          }),
          fields: "userEnteredValue",
        },
      });
    }
    requests.push({
      repeatCell: {
        range: {
          sheetId: sheet.sheetId,
          startRowIndex: headerRowNumber,
          endRowIndex: headerRowNumber + finalRows.length,
          startColumnIndex: columnIndexes.date,
          endColumnIndex: columnIndexes.date + 1,
        },
        cell: {
          userEnteredFormat: {
            numberFormat: { type: "DATE", pattern: "yyyy-mm-dd" },
          },
        },
        fields: "userEnteredFormat.numberFormat",
      },
    });
  }

  if (requests.length) {
    await googleApi(
      `spreadsheets/${encodeURIComponent(sheet.spreadsheetId)}:batchUpdate`,
      {
        method: "POST",
        body: JSON.stringify({ requests }),
      },
    );
  }
  return {
    records: finalRows.map(({ employeeCode, date, details }) => ({
      employeeCode,
      date,
      values: details,
    })),
  };
}

async function appendMonitoringEntries(
  spreadsheetId: string,
  sheetName: string,
  sheet: DashboardSheetProperties,
  entryChanges: EditableChange[][],
  isAbsentEntry: boolean,
) {
  const requiredFields: Record<string, string> = isAbsentEntry
    ? {
      week: "WEEK",
      date: "DATE",
      empcode: "EMPCODE",
      fullname: "FULL NAME",
      sectionbldg: "SECTION-BLDG",
      position: "POSITION",
      typeofleave: "TYPE OF LEAVE",
      withinformtocoordinator: "WITH INFORM TO COOR",
      withleaveform: "WITH LEAVE FORM",
      transfertoidr: "TRANSFER TO IDR",
    }
    : {
      week: "WEEK",
      date: "DATE",
      empcode: "EMPCODE",
      fullname: "FULLNAME",
      sectionbldg: "SECTION BLDG",
      position: "POSITION",
      timein: "TIME IN",
      lateperminute: "LATE PER MINUTE",
      label: "LABEL",
      transfertoidr: "TRANSFER TO IDR",
    };
  const entries = entryChanges.map((changes, index) => {
    const changesByField = new Map(
      changes.map(({ field, value }) => [field, value]),
    );
    const missingFields = Object.entries(requiredFields)
      .filter(([field]) => !changesByField.get(field)?.trim())
      .map(([, label]) => label);
    if (missingFields.length) {
      throw new HttpError(
        400,
        entryChanges.length > 1
          ? `Import entry ${index + 1} is missing: ${missingFields.join(", ")}.`
          : `Complete the required fields: ${missingFields.join(", ")}.`,
      );
    }
    const date = changesByField.get("date") || "";
    const dateSerial = googleDateSerial(date, "Enter a valid date.");
    const monthName = tardinessMonthNames[Number(date.slice(5, 7)) - 1];
    if (!monthName) throw new HttpError(400, "Enter a valid date.");
    return {
      changes,
      changesByField,
      dateSerial,
      monthName,
      employeeCode: requireEmployeeCode(changesByField.get("empcode")),
      rowIndex: -1,
      occurrence: 0,
    };
  });
  const valuesResult = await googleApi(
    `spreadsheets/${encodeURIComponent(spreadsheetId)}/values/${
      sheetRange(sheetName, "A1:ZZ10000")
    }`,
  );
  const values = Array.isArray(valuesResult.values)
    ? valuesResult.values as unknown[][]
    : [];
  const monitoringTable = findTardinessHeader(
    values,
    isAbsentEntry ? absentEntryColumnAliases : tardinessEntryColumnAliases,
  );
  const firstRowIndex = values.length;
  const finalRowIndex = firstRowIndex + entries.length;
  if (firstRowIndex < monitoringTable.headerRowNumber) {
    throw new HttpError(
      400,
      "Could not determine where to add the monitoring entry.",
    );
  }
  if (finalRowIndex > 10000) {
    throw new HttpError(
      400,
      `The monitoring sheet has reached the 10,000-row entry limit. Import no more than ${
        10000 - firstRowIndex
      } more rows.`,
    );
  }
  const rowCount = sheet.gridProperties?.rowCount;
  if (typeof rowCount !== "number" || rowCount < 1) {
    throw new HttpError(500, "Could not determine the monitoring sheet row count.");
  }
  entries.forEach((entry, index) => {
    entry.rowIndex = firstRowIndex + index;
  });

  const occurrenceGroups = new Map<
    string,
    Array<{ rowIndex: number; dateSerial: number; entryIndex: number | null }>
  >();
  const importedGroupKeys = new Set<string>();
  const addOccurrence = (
    key: string,
    occurrence: { rowIndex: number; dateSerial: number; entryIndex: number | null },
  ) => {
    const group = occurrenceGroups.get(key);
    if (group) group.push(occurrence);
    else occurrenceGroups.set(key, [occurrence]);
  };
  entries.forEach((entry, entryIndex) => {
    const monthKey = googleDateMonthKey(entry.dateSerial);
    const key = `${entry.employeeCode}|${monthKey}`;
    importedGroupKeys.add(key);
    addOccurrence(key, {
      rowIndex: entry.rowIndex,
      dateSerial: entry.dateSerial,
      entryIndex,
    });
  });
  for (
    let currentRowIndex = monitoringTable.headerRowNumber;
    currentRowIndex < values.length;
    currentRowIndex++
  ) {
    const row = values[currentRowIndex] || [];
    const employeeCode = String(
      row[monitoringTable.columnIndexes.empcode] ?? "",
    ).trim().toUpperCase();
    const dateSerial = attendanceHeaderDateSerial(
      row[monitoringTable.columnIndexes.date],
    );
    if (!employeeCode || dateSerial === null) continue;
    const key = `${employeeCode}|${googleDateMonthKey(dateSerial)}`;
    if (!importedGroupKeys.has(key)) continue;
    addOccurrence(key, {
      rowIndex: currentRowIndex,
      dateSerial,
      entryIndex: null,
    });
  }

  const requests: Record<string, unknown>[] = [];
  for (const occurrences of occurrenceGroups.values()) {
    occurrences.sort((left, right) =>
      left.dateSerial - right.dateSerial || left.rowIndex - right.rowIndex
    );
    occurrences.forEach((occurrence, index) => {
      const value = index + 1;
      if (occurrence.entryIndex !== null) {
        entries[occurrence.entryIndex].occurrence = value;
        return;
      }
      const currentOccurrence = String(
        values[occurrence.rowIndex]?.[
          monitoringTable.columnIndexes.occurrence
        ] ?? "",
      ).trim();
      if (currentOccurrence === String(value)) return;
      requests.push({
        updateCells: {
          range: {
            sheetId: sheet.sheetId,
            startRowIndex: occurrence.rowIndex,
            endRowIndex: occurrence.rowIndex + 1,
            startColumnIndex: monitoringTable.columnIndexes.occurrence,
            endColumnIndex: monitoringTable.columnIndexes.occurrence + 1,
          },
          rows: [{
            values: [{
              userEnteredValue: { stringValue: String(value) },
            }],
          }],
          fields: "userEnteredValue",
        },
      });
    });
  }
  if (finalRowIndex > rowCount) {
    requests.push({
      appendDimension: {
        sheetId: sheet.sheetId,
        dimension: "ROWS",
        length: finalRowIndex - rowCount,
      },
    });
  }
  entries.forEach((entry) => {
    const updates = isAbsentEntry
      ? [
        ...entry.changes,
        { field: "month", value: entry.monthName },
        { field: "occurrence", value: String(entry.occurrence) },
      ]
      : [
        ...entry.changes,
        { field: "month", value: entry.monthName },
        { field: "occurrence", value: String(entry.occurrence) },
        {
          field: "laterange",
          value: getTardinessLateRange(
            entry.changesByField.get("label") || "",
          ),
        },
      ];
    for (const { field, value } of updates) {
      const isDate = field === "date";
      const cellData = isDate
        ? {
          userEnteredValue: { numberValue: entry.dateSerial },
          userEnteredFormat: {
            numberFormat: {
              type: "DATE",
              pattern: dashboardDateNumberFormat,
            },
          },
        }
        : value
        ? { userEnteredValue: { stringValue: value } }
        : {};
      requests.push({
        updateCells: {
          range: {
            sheetId: sheet.sheetId,
            startRowIndex: entry.rowIndex,
            endRowIndex: entry.rowIndex + 1,
            startColumnIndex: monitoringTable.columnIndexes[field],
            endColumnIndex: monitoringTable.columnIndexes[field] + 1,
          },
          rows: [{ values: [cellData] }],
          fields: isDate
            ? "userEnteredValue,userEnteredFormat.numberFormat"
            : "userEnteredValue",
        },
      });
    }
  });
  await googleApi(
    `spreadsheets/${encodeURIComponent(spreadsheetId)}:batchUpdate`,
    {
      method: "POST",
      body: JSON.stringify({ requests }),
    },
  );
  return {
    added: true,
    addedRows: entries.length,
    rowNumber: firstRowIndex + 1,
  };
}

let cachedTardinessDriveToken: {
  accessToken: string;
  expiresAt: number;
} | null = null;

async function getTardinessDriveAccessToken(): Promise<string> {
  if (
    cachedTardinessDriveToken &&
    cachedTardinessDriveToken.expiresAt > Date.now() + 60_000
  ) {
    return cachedTardinessDriveToken.accessToken;
  }

  const clientId = Deno.env.get("TARDINESS_DRIVE_CLIENT_ID")?.trim();
  const clientSecret = Deno.env.get("TARDINESS_DRIVE_CLIENT_SECRET")?.trim();
  const refreshToken = Deno.env.get("TARDINESS_DRIVE_REFRESH_TOKEN")?.trim();
  if (!clientId || !clientSecret || !refreshToken) {
    throw new HttpError(
      503,
      "Server-side tardiness Drive authorization is not configured.",
    );
  }

  const requestBody = new URLSearchParams({
    client_id: clientId,
    client_secret: clientSecret,
    refresh_token: refreshToken,
    grant_type: "refresh_token",
  });
  let response: Response;
  try {
    response = await fetch("https://oauth2.googleapis.com/token", {
      method: "POST",
      headers: { "Content-Type": "application/x-www-form-urlencoded" },
      body: requestBody,
    });
  } catch {
    throw new HttpError(502, "Could not reach Google authorization.");
  }

  const responseText = await response.text();
  let tokenResult: {
    access_token?: unknown;
    expires_in?: unknown;
  };
  try {
    tokenResult = JSON.parse(responseText);
  } catch {
    throw new HttpError(
      502,
      "Google returned an unreadable Drive authorization response.",
    );
  }
  if (!response.ok || typeof tokenResult.access_token !== "string") {
    throw new HttpError(
      502,
      "Google could not authorize the configured backup account. Check its server-side Drive credentials.",
    );
  }

  cachedTardinessDriveToken = {
    accessToken: tokenResult.access_token,
    expiresAt: Date.now() + (Number(tokenResult.expires_in) || 3600) * 1000,
  };
  return cachedTardinessDriveToken.accessToken;
}

async function getMonitoringArchiveDestination(folderName: string): Promise<{
  folderId: string;
  accessToken: string;
}> {
  const rootFolderId = Deno.env.get("TARDINESS_ARCHIVE_FOLDER_ID")?.trim();
  if (!rootFolderId) {
    throw new HttpError(
      503,
      "The Google Drive monitoring archive folder is not configured.",
    );
  }
  const rootFolder = await googleDriveApi(
    `files/${encodeURIComponent(rootFolderId)}?fields=id,mimeType&supportsAllDrives=true`,
  ) as { id?: string; mimeType?: string };
  if (
    rootFolder.id !== rootFolderId ||
    rootFolder.mimeType !== "application/vnd.google-apps.folder"
  ) {
    throw new HttpError(
      500,
      "The configured Google Drive monitoring archive location is unavailable.",
    );
  }

  const query = new URLSearchParams({
    q: `'${rootFolderId}' in parents and mimeType = 'application/vnd.google-apps.folder' and trashed = false`,
    fields: "files(id,name,mimeType)",
    pageSize: "1000",
    supportsAllDrives: "true",
    includeItemsFromAllDrives: "true",
  });
  const listing = await googleDriveApi(`files?${query}`) as {
    files?: Array<{ id?: string; name?: string; mimeType?: string }>;
  };
  const matchingFolders = (listing.files || []).filter((folder) =>
    folder.name === folderName &&
    folder.mimeType === "application/vnd.google-apps.folder" &&
    typeof folder.id === "string"
  );
  if (matchingFolders.length !== 1) {
    throw new HttpError(
      matchingFolders.length ? 409 : 404,
      matchingFolders.length
        ? `More than one "${folderName}" folder exists in the configured Drive archive location.`
        : `Could not find the "${folderName}" folder in the configured Drive archive location.`,
    );
  }

  const folderId = matchingFolders[0].id!;
  const accessToken = await getTardinessDriveAccessToken();
  const authorizedFolder = await googleDriveApi(
    `files/${encodeURIComponent(folderId)}?fields=id,mimeType&supportsAllDrives=true`,
    {},
    accessToken,
  ) as { id?: string; mimeType?: string };
  if (
    authorizedFolder.id !== folderId ||
    authorizedFolder.mimeType !== "application/vnd.google-apps.folder"
  ) {
    throw new HttpError(
      403,
      `The authorized Google account cannot access the "${folderName}" folder.`,
    );
  }
  return { folderId, accessToken };
}

async function createAbsentAttendanceArchive(
  spreadsheetId: string,
  sheetName: string,
  userId: string,
  rawRows: unknown,
) {
  const headers = [
    "MONTH",
    "WEEK",
    "DATE",
    "EMPCODE",
    "FULL NAME",
    "SECTION-BLDG",
    "POSITION",
    "OCCURRENCE",
  ];
  if (!Array.isArray(rawRows) || !rawRows.length) {
    throw new HttpError(400, "There are no absent records in the selected date range to back up.");
  }
  if (rawRows.length > maxAbsentArchiveRows) {
    throw new HttpError(
      413,
      `An absent archive cannot contain more than ${maxAbsentArchiveRows} records.`,
    );
  }
  const rows = rawRows.map((row, rowIndex) => {
    if (!Array.isArray(row) || row.length !== headers.length) {
      throw new HttpError(400, `Absent record ${rowIndex + 1} has an invalid number of columns.`);
    }
    const values = row.map((value) => {
      if (
        value !== null && value !== undefined &&
        typeof value !== "string" && typeof value !== "number"
      ) {
        throw new HttpError(400, `Absent record ${rowIndex + 1} contains an invalid cell value.`);
      }
      return String(value ?? "");
    });
    const date = values[2];
    googleDateSerial(
      date,
      `Absent record ${rowIndex + 1} has an invalid date.`,
    );
    const monthName = tardinessMonthNames[Number(date.slice(5, 7)) - 1];
    if (normalizeHeader(values[0]) !== normalizeHeader(monthName)) {
      throw new HttpError(400, `Absent record ${rowIndex + 1} has an invalid month.`);
    }
    const week = Number(values[1]);
    if (!Number.isInteger(week) || week < 1 || week > 53) {
      throw new HttpError(400, `Absent record ${rowIndex + 1} has an invalid week.`);
    }
    const occurrence = Number(values[7]);
    if (!Number.isInteger(occurrence) || occurrence < 1) {
      throw new HttpError(400, `Absent record ${rowIndex + 1} has an invalid occurrence.`);
    }
    return values;
  });

  const sourceFile = await googleDriveApi(
    `files/${encodeURIComponent(spreadsheetId)}?fields=mimeType&supportsAllDrives=true`,
  ) as { mimeType?: string };
  if (sourceFile.mimeType !== "application/vnd.google-apps.spreadsheet") {
    throw new HttpError(400, "The assigned file is not a Google spreadsheet.");
  }
  const { folderId: archiveFolderId, accessToken: googleDriveAccessToken } =
    await getMonitoringArchiveDestination("ABSENT MONITORING ARCHIVE");

  const dateParts = new Intl.DateTimeFormat("en-US", {
    timeZone: "Asia/Manila",
    year: "numeric",
    month: "2-digit",
    day: "2-digit",
  }).formatToParts(new Date());
  const dateValues = Object.fromEntries(
    dateParts
      .filter((part) => part.type !== "literal")
      .map((part) => [part.type, part.value]),
  );
  const monthNames = [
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
  const archiveName =
    `# ABSENT MONITORING ARCHIVED - ${monthNames[Number(dateValues.month) - 1]} ${dateValues.day}, ${dateValues.year}`;
  const values = [headers, ...rows];
  let archiveSpreadsheetId = "";
  let archiveRegistered = false;
  try {
    const createQuery = new URLSearchParams({
      supportsAllDrives: "true",
      fields: "id,name,parents,webViewLink",
    });
    const created = await googleDriveApi(
      `files?${createQuery}`,
      {
        method: "POST",
        body: JSON.stringify({
          name: archiveName,
          mimeType: "application/vnd.google-apps.spreadsheet",
          parents: [archiveFolderId],
          appProperties: {
            madamArchiveType: "absent",
            sourceSpreadsheetId: spreadsheetId,
            sourceSheetName: sheetName,
          },
        }),
      },
      googleDriveAccessToken,
    ) as { id?: string; webViewLink?: string };
    if (!created.id) {
      throw new HttpError(502, "Google Sheets did not return the archive file ID.");
    }
    archiveSpreadsheetId = created.id;

    const archiveMetadata = await googleApi(
      spreadsheetMetadataPath(archiveSpreadsheetId),
    ) as SheetMetadata;
    const archiveSheet = archiveMetadata.sheets?.[0]?.properties;
    if (typeof archiveSheet?.sheetId !== "number" || !archiveSheet.title) {
      throw new HttpError(502, "Could not find the absent archive's initial tab.");
    }
    const sheetRequests: Record<string, unknown>[] = [{
      updateSheetProperties: {
        properties: {
          sheetId: archiveSheet.sheetId,
          title: archiveName,
          gridProperties: {
            rowCount: Math.max(
              archiveSheet.gridProperties?.rowCount || 0,
              values.length,
            ),
            columnCount: Math.max(
              archiveSheet.gridProperties?.columnCount || 0,
              headers.length,
            ),
          },
        },
        fields: "title,gridProperties.rowCount,gridProperties.columnCount",
      },
    }];
    await googleApi(
      `spreadsheets/${encodeURIComponent(archiveSpreadsheetId)}:batchUpdate`,
      {
        method: "POST",
        body: JSON.stringify({ requests: sheetRequests }),
      },
    );
    const archiveRange = sheetRange(
      archiveName,
      `A1:H${values.length}`,
    );
    const valueQuery = new URLSearchParams({ valueInputOption: "RAW" });
    await googleApi(
      `spreadsheets/${encodeURIComponent(archiveSpreadsheetId)}/values/${archiveRange}?${valueQuery}`,
      {
        method: "PUT",
        body: JSON.stringify({ values }),
      },
    );
    const archiveResult = await googleApi(
      `spreadsheets/${encodeURIComponent(archiveSpreadsheetId)}/values/${archiveRange}`,
    );
    const archivedValues = Array.isArray(archiveResult.values)
      ? archiveResult.values as unknown[][]
      : [];
    if (JSON.stringify(values) !== JSON.stringify(archivedValues)) {
      throw new HttpError(502, "The absent archive could not be verified.");
    }

    const { error: insertError } = await adminClient
      .from("tardiness_archives")
      .insert({
        source_spreadsheet_id: spreadsheetId,
        source_sheet_name: sheetName,
        archive_spreadsheet_id: archiveSpreadsheetId,
        archive_sheet_name: archiveName,
        archive_name: archiveName,
        archive_url: created.webViewLink ||
          `https://docs.google.com/spreadsheets/d/${archiveSpreadsheetId}/edit`,
        record_count: rows.length,
        created_by: userId,
      });
    if (insertError) {
      throw new HttpError(500, "Could not register the absent archive.");
    }
    archiveRegistered = true;
    return {
      archiveName,
      archiveUrl: created.webViewLink ||
        `https://docs.google.com/spreadsheets/d/${archiveSpreadsheetId}/edit`,
      archivedRows: rows.length,
    };
  } catch (error) {
    if (archiveSpreadsheetId && !archiveRegistered) {
      try {
        await googleDriveApi(
          `files/${encodeURIComponent(archiveSpreadsheetId)}?supportsAllDrives=true`,
          { method: "DELETE" },
          googleDriveAccessToken,
        );
      } catch (cleanupError) {
        console.error("Could not remove incomplete absent archive:", cleanupError);
      }
    }
    throw error;
  }
}

async function createTardinessArchive(
  spreadsheetId: string,
  sheetName: string,
  sheet: DashboardSheetProperties,
  userId: string,
  isAbsentEntry = false,
) {
  const sourceRange = sheetRange(sheetName, "A1:ZZ10000");
  const sourceResult = await googleApi(
    `spreadsheets/${encodeURIComponent(spreadsheetId)}/values/${sourceRange}`,
  );
  const sourceValues = Array.isArray(sourceResult.values)
    ? sourceResult.values as unknown[][]
    : [];
  const normalizeRows = (rows: unknown[][]) =>
    rows.map((row) => {
      const cells = Array.isArray(row) ? [...row] : [];
      while (
        cells.length &&
        (cells[cells.length - 1] === "" || cells[cells.length - 1] == null)
      ) {
        cells.pop();
      }
      return cells;
    });
  const table = findTardinessHeader(
    sourceValues,
    isAbsentEntry ? absentEntryColumnAliases : tardinessEntryColumnAliases,
  );
  const recordCount = sourceValues
    .slice(table.headerRowNumber)
    .filter((row) =>
      Array.isArray(row) &&
      row.some((value) => String(value ?? "").trim())
    ).length;
  if (!recordCount) {
    throw new HttpError(
      400,
      `There are no ${isAbsentEntry ? "absent" : "tardiness"} entries to back up.`,
    );
  }

  const sourceFile = await googleDriveApi(
    `files/${encodeURIComponent(spreadsheetId)}?fields=mimeType&supportsAllDrives=true`,
  ) as { mimeType?: string };
  if (sourceFile.mimeType !== "application/vnd.google-apps.spreadsheet") {
    throw new HttpError(400, "The assigned file is not a Google spreadsheet.");
  }
  const archiveType = isAbsentEntry ? "ABSENT" : "TARDINESS";
  const { folderId: archiveFolderId, accessToken: googleDriveAccessToken } =
    await getMonitoringArchiveDestination(
      `${archiveType} MONITORING ARCHIVE`,
    );

  const timestamp = new Date();
  const dateParts = new Intl.DateTimeFormat("en-US", {
    timeZone: "Asia/Manila",
    year: "numeric",
    month: "2-digit",
    day: "2-digit",
  }).formatToParts(timestamp);
  const dateValues = Object.fromEntries(
    dateParts
      .filter((part) => part.type !== "literal")
      .map((part) => [part.type, part.value]),
  );
  const monthNames = [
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
  const monthIndex = Number(dateValues.month) - 1;
  const dateLabel =
    `${monthNames[monthIndex]} ${dateValues.day}, ${dateValues.year}`;
  const archiveName =
    `# ${isAbsentEntry ? "ABSENT" : "TARDINESS"} MONITORING ARCHIVED - ${dateLabel}`;
  let archiveSpreadsheetId = "";
  let archiveRegistered = false;
  try {
    const createQuery = new URLSearchParams({
      supportsAllDrives: "true",
      fields: "id,name,parents,webViewLink",
    });
    const created = await googleDriveApi(
      `files?${createQuery}`,
      {
        method: "POST",
        body: JSON.stringify({
          name: archiveName,
          mimeType: "application/vnd.google-apps.spreadsheet",
          parents: [archiveFolderId],
          appProperties: {
            madamArchiveType: isAbsentEntry ? "absent" : "tardiness",
            sourceSpreadsheetId: spreadsheetId,
            sourceSheetName: sheetName,
          },
        }),
      },
      googleDriveAccessToken,
    ) as { id?: string; webViewLink?: string };
    if (!created.id) {
      throw new HttpError(502, "Google Sheets did not return the backup file ID.");
    }
    archiveSpreadsheetId = created.id;
    const createdMetadata = await googleApi(
      spreadsheetMetadataPath(archiveSpreadsheetId),
    ) as {
      sheets?: Array<{ properties?: { sheetId?: number } }>;
    };
    const defaultSheetId = createdMetadata.sheets?.[0]?.properties?.sheetId;
    if (typeof defaultSheetId !== "number") {
      throw new HttpError(502, "Could not find the backup spreadsheet's initial tab.");
    }

    const copiedSheet = await googleApi(
      `spreadsheets/${encodeURIComponent(spreadsheetId)}/sheets/${
        sheet.sheetId
      }:copyTo`,
      {
        method: "POST",
        body: JSON.stringify({ destinationSpreadsheetId: archiveSpreadsheetId }),
      },
    ) as { sheetId?: number };
    if (typeof copiedSheet.sheetId !== "number") {
      throw new HttpError(502, "Google Sheets did not return the copied tab ID.");
    }

    const sheetRequests: Record<string, unknown>[] = [{
      updateSheetProperties: {
        properties: { sheetId: copiedSheet.sheetId, title: archiveName },
        fields: "title",
      },
    }];
    if (defaultSheetId !== copiedSheet.sheetId) {
      sheetRequests.push({ deleteSheet: { sheetId: defaultSheetId } });
    }
    await googleApi(
      `spreadsheets/${encodeURIComponent(archiveSpreadsheetId)}:batchUpdate`,
      {
        method: "POST",
        body: JSON.stringify({ requests: sheetRequests }),
      },
    );

    const archiveRange = sheetRange(archiveName, "A1:ZZ10000");
    const archiveResult = await googleApi(
      `spreadsheets/${encodeURIComponent(archiveSpreadsheetId)}/values/${archiveRange}`,
    );
    const archiveValues = Array.isArray(archiveResult.values)
      ? archiveResult.values as unknown[][]
      : [];
    if (
      JSON.stringify(normalizeRows(sourceValues)) !==
        JSON.stringify(normalizeRows(archiveValues))
    ) {
      throw new HttpError(
        502,
        "The backup copy did not match the current table. The current data was left unchanged.",
      );
    }

    const { error: insertError } = await adminClient
      .from("tardiness_archives")
      .insert({
        source_spreadsheet_id: spreadsheetId,
        source_sheet_name: sheetName,
        archive_spreadsheet_id: archiveSpreadsheetId,
        archive_sheet_name: archiveName,
        archive_name: archiveName,
        archive_url: created.webViewLink ||
          `https://docs.google.com/spreadsheets/d/${archiveSpreadsheetId}/edit`,
        record_count: recordCount,
        created_by: userId,
      });
    if (insertError) {
      throw new HttpError(500, "Could not register the verified backup.");
    }
    archiveRegistered = true;

    try {
      const currentResult = await googleApi(
        `spreadsheets/${encodeURIComponent(spreadsheetId)}/values/${sourceRange}`,
      );
      const currentValues = Array.isArray(currentResult.values)
        ? currentResult.values as unknown[][]
        : [];
      if (
        JSON.stringify(normalizeRows(sourceValues)) !==
          JSON.stringify(normalizeRows(currentValues))
      ) {
        throw new HttpError(
          409,
          "The current table changed during backup. The backup was saved, but the live data was left unchanged.",
        );
      }
      const clearRange = sheetRange(
        sheetName,
        `A${table.headerRowNumber + 1}:ZZ10000`,
      );
      await googleApi(
        `spreadsheets/${encodeURIComponent(spreadsheetId)}/values/${clearRange}:clear`,
        { method: "POST", body: "{}" },
      );
    } catch (error) {
      const message = error instanceof Error
        ? error.message
        : "Google Sheets returned an unexpected error.";
      throw new HttpError(
        502,
        `The backup was saved, but the current table was not cleared: ${message}`,
      );
    }

    return {
      archiveName,
      archiveUrl: created.webViewLink ||
        `https://docs.google.com/spreadsheets/d/${archiveSpreadsheetId}/edit`,
      archivedRows: recordCount,
    };
  } catch (error) {
    if (archiveSpreadsheetId && !archiveRegistered) {
      try {
        await googleDriveApi(
          `files/${encodeURIComponent(archiveSpreadsheetId)}?supportsAllDrives=true`,
          { method: "DELETE" },
          googleDriveAccessToken,
        );
      } catch (cleanupError) {
        console.error("Could not remove incomplete monitoring backup:", cleanupError);
      }
    }
    throw error;
  }
}

async function createAttendanceArchive(
  spreadsheetId: string,
  sheetName: string,
  sheet: DashboardSheetProperties,
  spreadsheetName: string,
) {
  const rowCount = sheet.gridProperties?.rowCount;
  const columnCount = sheet.gridProperties?.columnCount;
  if (
    typeof rowCount !== "number" || rowCount < 1 ||
    typeof columnCount !== "number" || columnCount < 1
  ) {
    throw new HttpError(
      500,
      "Could not determine the size of the selected Attendance sheet.",
    );
  }
  const scanEndColumnIndex = Math.min(
    columnCount - 1,
    googleSheetsMaxColumnIndex,
  );
  const headerRange = sheetRange(
    sheetName,
    `A1:${spreadsheetColumnName(scanEndColumnIndex)}50`,
  );
  const headerQuery = new URLSearchParams({
    valueRenderOption: "UNFORMATTED_VALUE",
  });
  const headerResult = await googleApi(
    `spreadsheets/${encodeURIComponent(spreadsheetId)}/values/${headerRange}?${headerQuery}`,
  );
  const headerValues = Array.isArray(headerResult.values)
    ? headerResult.values as unknown[][]
    : [];
  const attendanceHeader = findAttendanceHeader(headerValues);
  const headerRow = headerValues[attendanceHeader.rowNumber - 1] || [];
  const subheaderRow = headerValues[attendanceHeader.rowNumber] || [];
  const normalizedSheetName = normalizeHeader(sheetName);
  const isManningSheet = ["manning", "manningsheet"].includes(
    normalizedSheetName,
  );
  const isRelieverSheet = normalizedSheetName === "attendancereliever";
  const isCrossTrainingSheet =
    normalizedSheetName === "attendancecrosstraining";
  const isMainFileAttendance = normalizeHeader(spreadsheetName) === "mainfile" &&
    normalizedSheetName === "attendance";
  const isGroupedSheet = isManningSheet || isRelieverSheet ||
    isCrossTrainingSheet ||
    isMainFileAttendance;
  const dateColumnStartIndex = isGroupedSheet ? 22 : 5;
  const fieldLayouts: Array<Array<{ label: string; offset: number }>> =
    isManningSheet || isMainFileAttendance
      ? [
        attendanceManningFields,
        attendanceManningShiftOnlyFields,
        attendanceManningStatusOnlyFields,
      ]
      : isRelieverSheet
      ? [attendanceRelieverFields, attendanceRelieverLegacyFields]
      : isCrossTrainingSheet
      ? [attendanceCrossTrainingFields, attendanceCrossTrainingLegacyFields]
      : [];
  const dateColumnIndexes = new Set<number>();
  let hasSubheaderRow = false;
  for (
    let columnIndex = dateColumnStartIndex;
    columnIndex < headerRow.length;
    columnIndex += 1
  ) {
    if (attendanceHeaderDateSerial(headerRow[columnIndex]) === null) continue;
    const matchingLayout = fieldLayouts.find((layout) =>
      layout.every(({ label, offset }) =>
        normalizeHeader(subheaderRow[columnIndex + offset]) ===
          normalizeHeader(label)
      )
    );
    if (matchingLayout) {
      hasSubheaderRow = true;
      matchingLayout.forEach(({ offset }) =>
        dateColumnIndexes.add(columnIndex + offset)
      );
    } else {
      dateColumnIndexes.add(columnIndex);
    }
  }
  if (!dateColumnIndexes.size) {
    throw new HttpError(
      400,
      "No dated attendance columns were found. The Attendance sheet was not changed.",
    );
  }

  const firstEmployeeRowIndex = attendanceHeader.rowNumber +
    (hasSubheaderRow ? 1 : 0);
  const nameColumnIndexes = headerRow
    .map((value, index) =>
      ["fullname", "employee", "employeename", "name"].includes(
        normalizeHeader(value),
      )
        ? index
        : -1
    )
    .filter((index) => index >= 0);
  let lastUsedColumnIndex = attendanceMaxColumnIndex;
  headerValues.forEach((row) => {
    if (!Array.isArray(row)) return;
    row.forEach((value, index) => {
      if (hasCellData(value)) {
        lastUsedColumnIndex = Math.max(lastUsedColumnIndex, index);
      }
    });
  });
  lastUsedColumnIndex = Math.min(
    lastUsedColumnIndex,
    googleSheetsMaxColumnIndex,
  );
  const sourceRangeSuffix =
    `A1:${spreadsheetColumnName(lastUsedColumnIndex)}${rowCount}`;
  const sourceRange = sheetRange(sheetName, sourceRangeSuffix);
  const rawValueQuery = new URLSearchParams({
    valueRenderOption: "UNFORMATTED_VALUE",
  });
  const sourceResult = await googleApi(
    `spreadsheets/${
      encodeURIComponent(spreadsheetId)
    }/values/${sourceRange}?${rawValueQuery}`,
  );
  const sourceValues = Array.isArray(sourceResult.values)
    ? sourceResult.values as unknown[][]
    : [];
  const employeeRowIndexes: number[] = [];
  let archivedEntries = 0;
  for (
    let rowIndex = firstEmployeeRowIndex;
    rowIndex < sourceValues.length && rowIndex < rowCount;
    rowIndex += 1
  ) {
    const row = sourceValues[rowIndex] || [];
    const hasEmployeeIdentity = hasCellData(
      row[attendanceHeader.empCodeColumnIndex],
    ) || nameColumnIndexes.some((columnIndex) =>
      hasCellData(row[columnIndex])
    );
    if (!hasEmployeeIdentity) continue;
    employeeRowIndexes.push(rowIndex);
    dateColumnIndexes.forEach((columnIndex) => {
      if (hasCellData(row[columnIndex])) archivedEntries += 1;
    });
  }
  if (!employeeRowIndexes.length || !archivedEntries) {
    throw new HttpError(
      400,
      "There are no dated attendance entries to back up. The Attendance sheet was not changed.",
    );
  }

  const dateColumns = [...dateColumnIndexes].sort((first, second) =>
    first - second
  );
  const columnSegments: Array<{ start: number; end: number }> = [];
  dateColumns.forEach((columnIndex) => {
    const currentSegment = columnSegments[columnSegments.length - 1];
    if (currentSegment && columnIndex === currentSegment.end + 1) {
      currentSegment.end = columnIndex;
    } else {
      columnSegments.push({ start: columnIndex, end: columnIndex });
    }
  });
  const employeeRowSegments: Array<{ start: number; end: number }> = [];
  employeeRowIndexes.forEach((rowIndex) => {
    const currentSegment = employeeRowSegments[
      employeeRowSegments.length - 1
    ];
    if (currentSegment && rowIndex === currentSegment.end + 1) {
      currentSegment.end = rowIndex;
    } else {
      employeeRowSegments.push({ start: rowIndex, end: rowIndex });
    }
  });
  const escapedSheetName = `'${sheetName.replace(/'/g, "''")}'!`;
  const clearRanges = employeeRowSegments.flatMap((rows) =>
    columnSegments.map((columns) =>
      `${escapedSheetName}${spreadsheetColumnName(columns.start)}${
        rows.start + 1
      }:${spreadsheetColumnName(columns.end)}${rows.end + 1}`
    )
  );

  const sourceFile = await googleDriveApi(
    `files/${encodeURIComponent(spreadsheetId)}?fields=mimeType&supportsAllDrives=true`,
  ) as { mimeType?: string };
  if (sourceFile.mimeType !== "application/vnd.google-apps.spreadsheet") {
    throw new HttpError(400, "The assigned file is not a Google spreadsheet.");
  }
  const { folderId: archiveFolderId, accessToken: googleDriveAccessToken } =
    await getMonitoringArchiveDestination("ATTENDANCE MONITORING ARCHIVE");
  const dateParts = new Intl.DateTimeFormat("en-US", {
    timeZone: "Asia/Manila",
    year: "numeric",
    month: "2-digit",
    day: "2-digit",
  }).formatToParts(new Date());
  const dateValues = Object.fromEntries(
    dateParts
      .filter((part) => part.type !== "literal")
      .map((part) => [part.type, part.value]),
  );
  const monthNames = [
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
  const archiveName =
    `# ATTENDANCE MONITORING ARCHIVED - ${monthNames[Number(dateValues.month) - 1]} ${dateValues.day}, ${dateValues.year}`;
  let archiveSpreadsheetId = "";
  let archiveUrl = "";
  let archiveVerified = false;
  const archiveRange = sheetRange(archiveName, sourceRangeSuffix);
  const normalizeRows = (rows: unknown[][]) =>
    rows.map((row) => {
      const cells = Array.isArray(row) ? [...row] : [];
      while (
        cells.length &&
        (cells[cells.length - 1] === "" || cells[cells.length - 1] == null)
      ) {
        cells.pop();
      }
      return cells;
    });
  try {
    const existingQuery = new URLSearchParams({
      q: `'${archiveFolderId}' in parents and name = '${archiveName}' and mimeType = 'application/vnd.google-apps.spreadsheet' and trashed = false`,
      fields: "files(id,name,webViewLink,appProperties)",
      pageSize: "100",
      supportsAllDrives: "true",
      includeItemsFromAllDrives: "true",
    });
    const existingResult = await googleDriveApi(
      `files?${existingQuery}`,
    ) as {
      files?: Array<{
        id?: string;
        webViewLink?: string;
        appProperties?: Record<string, string>;
      }>;
    };
    const existingArchives = (existingResult.files || []).filter((file) => {
      const properties = file.appProperties || {};
      return typeof file.id === "string" &&
        (!properties.madamArchiveType ||
          properties.madamArchiveType === "attendance") &&
        (!properties.sourceSpreadsheetId ||
          properties.sourceSpreadsheetId === spreadsheetId) &&
        (!properties.sourceSheetName ||
          properties.sourceSheetName === sheetName);
    });
    for (const existingArchive of existingArchives) {
      const candidateId = existingArchive.id;
      if (!candidateId) continue;
      const candidateMetadata = await googleApi(
        spreadsheetMetadataPath(candidateId),
      ) as SheetMetadata;
      const hasArchiveTab = candidateMetadata.sheets?.some((candidateSheet) =>
        candidateSheet.properties?.title === archiveName
      );
      if (!hasArchiveTab) continue;
      const candidateResult = await googleApi(
        `spreadsheets/${
          encodeURIComponent(candidateId)
        }/values/${archiveRange}?${rawValueQuery}`,
      );
      const candidateValues = Array.isArray(candidateResult.values)
        ? candidateResult.values as unknown[][]
        : [];
      if (
        JSON.stringify(normalizeRows(sourceValues)) !==
          JSON.stringify(normalizeRows(candidateValues))
      ) continue;
      archiveSpreadsheetId = candidateId;
      archiveUrl = existingArchive.webViewLink ||
        `https://docs.google.com/spreadsheets/d/${candidateId}/edit`;
      archiveVerified = true;
      break;
    }

    if (!archiveVerified) {
      const createQuery = new URLSearchParams({
        supportsAllDrives: "true",
        fields: "id,name,parents,webViewLink",
      });
      const created = await googleDriveApi(
        `files?${createQuery}`,
        {
          method: "POST",
          body: JSON.stringify({
            name: archiveName,
            mimeType: "application/vnd.google-apps.spreadsheet",
            parents: [archiveFolderId],
            appProperties: {
              madamArchiveType: "attendance",
              sourceSpreadsheetId: spreadsheetId,
              sourceSheetName: sheetName,
            },
          }),
        },
        googleDriveAccessToken,
      ) as { id?: string; webViewLink?: string };
      if (!created.id) {
        throw new HttpError(
          502,
          "Google Drive did not return the archive file ID.",
        );
      }
      archiveSpreadsheetId = created.id;
      archiveUrl = created.webViewLink ||
        `https://docs.google.com/spreadsheets/d/${archiveSpreadsheetId}/edit`;

      const archiveMetadata = await googleApi(
        spreadsheetMetadataPath(archiveSpreadsheetId),
      ) as SheetMetadata;
      const defaultSheetId = archiveMetadata.sheets?.[0]?.properties?.sheetId;
      if (typeof defaultSheetId !== "number") {
        throw new HttpError(
          502,
          "Could not find the Attendance archive's initial tab.",
        );
      }
      const copiedSheet = await googleApi(
        `spreadsheets/${encodeURIComponent(spreadsheetId)}/sheets/${
          sheet.sheetId
        }:copyTo`,
        {
          method: "POST",
          body: JSON.stringify({
            destinationSpreadsheetId: archiveSpreadsheetId,
          }),
        },
      ) as { sheetId?: number };
      if (typeof copiedSheet.sheetId !== "number") {
        throw new HttpError(
          502,
          "Google Sheets did not return the copied Attendance tab.",
        );
      }
      const sheetRequests: Record<string, unknown>[] = [{
        updateSheetProperties: {
          properties: { sheetId: copiedSheet.sheetId, title: archiveName },
          fields: "title",
        },
      }];
      if (defaultSheetId !== copiedSheet.sheetId) {
        sheetRequests.push({ deleteSheet: { sheetId: defaultSheetId } });
      }
      await googleApi(
        `spreadsheets/${encodeURIComponent(archiveSpreadsheetId)}:batchUpdate`,
        {
          method: "POST",
          body: JSON.stringify({ requests: sheetRequests }),
        },
      );

      await googleApi(
        `spreadsheets/${encodeURIComponent(archiveSpreadsheetId)}/values/${archiveRange}:clear`,
        { method: "POST", body: "{}" },
      );
      const rawInputQuery = new URLSearchParams({ valueInputOption: "RAW" });
      const nonEmptyRowBlocks: Array<{ start: number; end: number }> = [];
      sourceValues.forEach((row, rowIndex) => {
        if (!Array.isArray(row) || !row.some(hasCellData)) return;
        const currentBlock = nonEmptyRowBlocks[
          nonEmptyRowBlocks.length - 1
        ];
        if (currentBlock && rowIndex === currentBlock.end) {
          currentBlock.end += 1;
        } else {
          nonEmptyRowBlocks.push({ start: rowIndex, end: rowIndex + 1 });
        }
      });
      for (const block of nonEmptyRowBlocks) {
        for (
          let startIndex = block.start;
          startIndex < block.end;
          startIndex += 200
        ) {
          const endIndex = Math.min(startIndex + 200, block.end);
          const valuesRange = sheetRange(
            archiveName,
            `A${startIndex + 1}:${
              spreadsheetColumnName(lastUsedColumnIndex)
            }${endIndex}`,
          );
          await googleApi(
            `spreadsheets/${
              encodeURIComponent(archiveSpreadsheetId)
            }/values/${valuesRange}?${rawInputQuery}`,
            {
              method: "PUT",
              body: JSON.stringify({
                values: sourceValues.slice(startIndex, endIndex),
              }),
            },
          );
        }
      }
      const archiveResult = await googleApi(
        `spreadsheets/${
          encodeURIComponent(archiveSpreadsheetId)
        }/values/${archiveRange}?${rawValueQuery}`,
      );
      const archiveValues = Array.isArray(archiveResult.values)
        ? archiveResult.values as unknown[][]
        : [];
      if (
        JSON.stringify(normalizeRows(sourceValues)) !==
          JSON.stringify(normalizeRows(archiveValues))
      ) {
        throw new HttpError(
          502,
          "The Attendance archive did not match the live sheet. The source data was left unchanged.",
        );
      }
      archiveVerified = true;
    }

    const currentResult = await googleApi(
      `spreadsheets/${
        encodeURIComponent(spreadsheetId)
      }/values/${sourceRange}?${rawValueQuery}`,
    );
    const currentValues = Array.isArray(currentResult.values)
      ? currentResult.values as unknown[][]
      : [];
    if (
      JSON.stringify(normalizeRows(sourceValues)) !==
        JSON.stringify(normalizeRows(currentValues))
    ) {
      throw new HttpError(
        409,
        "The Attendance sheet changed during backup. The archive was saved, but live data was left unchanged.",
      );
    }
    try {
      await googleApi(
        `spreadsheets/${encodeURIComponent(spreadsheetId)}/values:batchClear`,
        {
          method: "POST",
          body: JSON.stringify({ ranges: clearRanges }),
        },
      );
    } catch (error) {
      const message = error instanceof Error
        ? error.message
        : "Google Sheets returned an unexpected error.";
      throw new HttpError(
        502,
        `The Attendance archive was saved, but its dated entries were not cleared: ${message}`,
      );
    }
    return {
      archiveName,
      archiveUrl,
      archivedRows: employeeRowIndexes.length,
      clearedEntries: archivedEntries,
    };
  } catch (error) {
    if (archiveSpreadsheetId && !archiveVerified) {
      try {
        await googleDriveApi(
          `files/${encodeURIComponent(archiveSpreadsheetId)}?supportsAllDrives=true`,
          { method: "DELETE" },
          googleDriveAccessToken,
        );
      } catch (cleanupError) {
        console.error(
          "Could not remove incomplete Attendance archive:",
          cleanupError,
        );
      }
    }
    throw error;
  }
}

function findIdrHeader(values: unknown[][]): {
  headerRowNumber: number;
  columnIndexes: Record<string, number>;
} {
  for (let rowIndex = 0; rowIndex < Math.min(values.length, 50); rowIndex++) {
    const row = values[rowIndex] || [];
    const columnIndexes: Record<string, number> = {};
    let hasAllColumns = true;
    for (const [field, aliases] of Object.entries(idrEntryColumnAliases)) {
      const normalizedAliases = new Set(aliases.map(normalizeHeader));
      const matches = row.flatMap((header, index) =>
        index >= 1 &&
            index < 18 &&
            normalizedAliases.has(normalizeHeader(header))
          ? [index]
          : []
      );
      if (matches.length !== 1) {
        hasAllColumns = false;
        break;
      }
      columnIndexes[field] = matches[0];
    }
    if (hasAllColumns) {
      return { headerRowNumber: rowIndex + 1, columnIndexes };
    }
  }
  throw new HttpError(
    400,
    "The IDR sheet must have one unique column for each new-entry field.",
  );
}

function findEmployeeInLookupSheet(
  values: unknown[][],
  empCode: string,
  sheetLabel: string,
): {
  found: boolean;
  employee: { fullname: string; sectionbldg: string; position: string };
  missingFields: string[];
} {
  const employee = findEmployeesInLookupSheet(values, [empCode], sheetLabel)
    .get(empCode);
  if (!employee) {
    throw new HttpError(500, "Could not resolve the employee lookup.");
  }
  return employee;
}

function findEmployeesInLookupSheet(
  values: unknown[][],
  empCodes: string[],
  sheetLabel: string,
): Map<string, {
  found: boolean;
  employee: { fullname: string; sectionbldg: string; position: string };
  missingFields: string[];
}> {
  const columnAliases = {
    empcode: ["EMPCODE", "EMPLOYEE CODE", "EMP CODE"],
    fullname: ["FULLNAME", "FULL NAME", "EMPLOYEE NAME", "NAME"],
    sectionbldg: ["SECTION BLDG", "SECTION/BLDG"],
    position: ["POSITION"],
  };
  const headerCandidates: Array<{
    rowIndex: number;
    columns: Record<string, number>;
  }> = [];
  for (let rowIndex = 0; rowIndex < Math.min(values.length, 50); rowIndex++) {
    const row = values[rowIndex] || [];
    const columns: Record<string, number> = {};
    let hasRequiredColumns = true;
    for (const field of ["empcode", "fullname"] as const) {
      const aliases = columnAliases[field];
      const normalizedAliases = new Set(aliases.map(normalizeHeader));
      const matches = row.flatMap((header, index) =>
        normalizedAliases.has(normalizeHeader(header)) ? [index] : []
      );
      if (matches.length !== 1) {
        hasRequiredColumns = false;
        break;
      }
      columns[field] = matches[0];
    }
    if (!hasRequiredColumns) continue;
    for (const field of ["sectionbldg", "position"] as const) {
      const aliases = columnAliases[field];
      const normalizedAliases = new Set(aliases.map(normalizeHeader));
      const matches = row.flatMap((header, index) =>
        normalizedAliases.has(normalizeHeader(header)) ? [index] : []
      );
      if (matches.length === 1) columns[field] = matches[0];
    }
    headerCandidates.push({ rowIndex, columns });
  }
  if (headerCandidates.length !== 1) {
    throw new HttpError(
      400,
      `Could not uniquely locate EMPCODE and FULLNAME headers in the ${sheetLabel} sheet.`,
    );
  }

  const { rowIndex: headerRowIndex, columns } = headerCandidates[0];
  const requestedCodes = new Set(empCodes);
  const matchingRows = new Map<string, unknown[][]>();
  for (const row of values.slice(headerRowIndex + 1)) {
    const code = String(row?.[columns.empcode] ?? "").trim().toUpperCase();
    if (!requestedCodes.has(code)) continue;
    const matches = matchingRows.get(code);
    if (matches) matches.push(row);
    else matchingRows.set(code, [row]);
  }

  const employees = new Map<string, {
    found: boolean;
    employee: { fullname: string; sectionbldg: string; position: string };
    missingFields: string[];
  }>();
  for (const empCode of empCodes) {
    const matches = matchingRows.get(empCode) || [];
    if (!matches.length) {
      employees.set(empCode, {
        found: false,
        employee: { fullname: "", sectionbldg: "", position: "" },
        missingFields: [],
      });
      continue;
    }
    if (matches.length > 1) {
      throw new HttpError(
        409,
        `Employee code "${empCode}" appears more than once in the ${sheetLabel} sheet.`,
      );
    }
    const [employee] = matches;
    const sectionbldg = columns.sectionbldg === undefined
      ? ""
      : String(employee[columns.sectionbldg] ?? "").trim();
    const position = columns.position === undefined
      ? ""
      : String(employee[columns.position] ?? "").trim();
    const missingFields: string[] = [];
    if (!sectionbldg) missingFields.push("SECTION BLDG");
    if (!position) missingFields.push("POSITION");
    employees.set(empCode, {
      found: true,
      employee: {
        fullname: String(employee[columns.fullname] ?? "").trim(),
        sectionbldg,
        position,
      },
      missingFields,
    });
  }
  return employees;
}

function parsePlantillaRowChanges(
  value: unknown,
  allowedFields: Set<string>,
): Array<{ field: string; value: string }> {
  if (!Array.isArray(value) || value.length > 10) {
    throw new HttpError(400, "Choose valid employee fields.");
  }
  const changes: Array<{ field: string; value: string }> = [];
  const seenFields = new Set<string>();
  for (const entry of value) {
    if (!entry || typeof entry !== "object" || Array.isArray(entry)) {
      throw new HttpError(400, "Each change must contain a field and text value.");
    }
    const change = entry as { field?: unknown; value?: unknown };
    const field = normalizeHeader(change.field);
    const canonicalField = ["area", "areaassignment", "section"]
      .includes(field)
      ? "areaassignmentsection"
      : field === "postingnonposting"
      ? "posting"
      : field;
    if (
      !allowedFields.has(canonicalField) ||
      seenFields.has(canonicalField) ||
      typeof change.value !== "string" ||
      change.value.length > 5000
    ) {
      throw new HttpError(400, "Choose valid employee fields.");
    }
    seenFields.add(canonicalField);
    changes.push({ field: canonicalField, value: change.value.trim() });
  }
  return changes;
}

function plantillaColumnIndex(
  table: EmployeeTable,
  aliases: string[],
  label: string,
  sheetLabel = "ATTENDANCE CROSS TRAINING",
): number {
  const normalizedAliases = new Set(aliases.map(normalizeHeader));
  const matches = table.headers.flatMap((header, index) =>
    normalizedAliases.has(normalizeHeader(header)) ? [index] : []
  );
  if (matches.length !== 1) {
    throw new HttpError(
      400,
      `The ${sheetLabel} tab must contain exactly one ${label} column.`,
    );
  }
  return matches[0];
}

function optionalPlantillaColumnIndex(
  table: EmployeeTable,
  aliases: string[],
  label: string,
  sheetLabel: string,
): number {
  const normalizedAliases = new Set(aliases.map(normalizeHeader));
  const matches = table.headers.flatMap((header, index) =>
    normalizedAliases.has(normalizeHeader(header)) ? [index] : []
  );
  if (matches.length > 1) {
    throw new HttpError(
      400,
      `The ${sheetLabel} tab must contain at most one ${label} column.`,
    );
  }
  return matches[0] ?? -1;
}

function findMikaEmployee(
  values: unknown[][],
  empCode: string,
): {
  found: boolean;
  employee: { fullname: string; sectionbldg: string; position: string };
  missingFields: string[];
} {
  const matches = values.filter((row) =>
    String(row?.[0] ?? "").trim().toUpperCase() === empCode
  );
  if (!matches.length) {
    return {
      found: false,
      employee: { fullname: "", sectionbldg: "", position: "" },
      missingFields: [],
    };
  }
  if (matches.length > 1) {
    throw new HttpError(
      409,
      `Employee code "${empCode}" appears more than once in the MIKA sheet.`,
    );
  }
  const fullname = String(matches[0]?.[1] ?? "").trim();
  return {
    found: true,
    employee: { fullname, sectionbldg: "", position: "" },
    missingFields: fullname ? [] : ["FULLNAME"],
  };
}

function validateMikaUploadRows(value: unknown): string[][] {
  if (!Array.isArray(value) || value.length === 0) {
    throw new HttpError(400, "Upload at least one employee row.");
  }
  if (value.length > 5000) {
    throw new HttpError(400, "Upload no more than 5,000 employee rows at a time.");
  }

  const rows: string[][] = [];
  const seenEmployeeCodes = new Set<string>();
  let totalCharacters = 0;
  for (const [index, rawRow] of value.entries()) {
    if (!Array.isArray(rawRow) || rawRow.length !== 6) {
      throw new HttpError(
        400,
        `Row ${index + 1} must contain exactly six columns.`,
      );
    }
    const row: string[] = [];
    for (const rawCell of rawRow) {
      if (typeof rawCell !== "string") {
        throw new HttpError(400, `Row ${index + 1} contains invalid data.`);
      }
      const cell = rawCell.trim();
      if (cell.length > 1000) {
        throw new HttpError(
          400,
          `Row ${index + 1} contains a cell longer than 1,000 characters.`,
        );
      }
      totalCharacters += cell.length;
      if (totalCharacters > 2_000_000) {
        throw new HttpError(400, "The upload data is too large.");
      }
      row.push(cell);
    }
    if (!row[0]) {
      throw new HttpError(400, `Row ${index + 1} is missing the Employee No.`);
    }
    if (!row[1]) {
      throw new HttpError(400, `Row ${index + 1} is missing the Full Name.`);
    }
    const employeeCode = row[0].toUpperCase();
    if (seenEmployeeCodes.has(employeeCode)) {
      throw new HttpError(
        400,
        `Employee No. "${row[0]}" appears more than once.`,
      );
    }
    seenEmployeeCodes.add(employeeCode);
    rows.push(row);
  }
  return rows;
}

function getTardinessLateRange(label: string): string {
  const match = /(?:^|\D)([0-6])(?=\D|$)/.exec(label);
  return match ? tardinessLateRanges[match[1]] : "";
}

function googleDateSerial(
  value: string,
  errorMessage = "Enter a valid last-day date.",
): number {
  const match = value.match(/^(\d{4})-(\d{2})-(\d{2})$/);
  if (!match) throw new HttpError(400, errorMessage);
  const [, yearText, monthText, dayText] = match;
  const year = Number(yearText);
  const month = Number(monthText);
  const day = Number(dayText);
  const timestamp = Date.UTC(year, month - 1, day);
  const date = new Date(timestamp);
  if (
    date.getUTCFullYear() !== year || date.getUTCMonth() !== month - 1 ||
    date.getUTCDate() !== day
  ) {
    throw new HttpError(400, errorMessage);
  }
  return (timestamp - Date.UTC(1899, 11, 30)) / 86_400_000;
}

function googleDateMonthKey(serial: number): string {
  const date = new Date(
    Date.UTC(1899, 11, 30) + Math.floor(serial) * 86_400_000,
  );
  if (Number.isNaN(date.getTime())) {
    throw new HttpError(400, "Could not determine the monitoring date month.");
  }
  return `${date.getUTCFullYear()}-${String(date.getUTCMonth() + 1).padStart(2, "0")}`;
}

function googleDateIso(serial: number): string | null {
  const date = new Date(
    Date.UTC(1899, 11, 30) + Math.floor(serial) * 86_400_000,
  );
  if (Number.isNaN(date.getTime())) return null;
  return [
    date.getUTCFullYear(),
    String(date.getUTCMonth() + 1).padStart(2, "0"),
    String(date.getUTCDate()).padStart(2, "0"),
  ].join("-");
}

function validateChanges(
  changes: EditableChange[],
  options: DropdownOptions,
  customOptions: Record<string, string[]> = {},
  hiddenOptions: Record<string, string[]> = {},
): EditableChange[] {
  return changes.map(({ field, value }) => {
    if (field === "empcode") {
      return { field, value: requireEmployeeCode(value) };
    }
    if (field === "status") {
      const normalized = value.trim().toUpperCase();
      if (
        normalized &&
        !getActiveDropdownValues(
          "status",
          ["ACTIVE", "INACTIVE", "AWOL"],
          { options: customOptions, hiddenOptions },
        ).includes(normalized)
      ) {
        throw new HttpError(400, "Choose Active, Inactive, or AWOL for status.");
      }
      return { field, value: normalized };
    }
    if (field === "posting") {
      const normalized = value.trim().toUpperCase();
      if (
        normalized &&
        !getActiveDropdownValues(
          "posting",
          ["POSTING", "NON-POSTING"],
          { options: customOptions, hiddenOptions },
        ).includes(normalized)
      ) {
        throw new HttpError(400, "Choose Posting or Non-Posting.");
      }
      return { field, value: normalized };
    }
    const dropdownDefaults = manningDropdownDefaults[field];
    if (dropdownDefaults && value) {
      const normalized = value.trim().toUpperCase();
      if (
        !getActiveDropdownValues(
          field,
          dropdownDefaults,
          { options: customOptions, hiddenOptions },
        ).includes(normalized)
      ) {
        throw new HttpError(
          400,
          `Choose a valid ${field === "empstatus" ? "EMP STATUS" : field === "sex" ? "SEX" : "CIVILSTAT"} option.`,
        );
      }
      return { field, value: normalized };
    }
    if (manningDateFields.has(field) && value) googleDateSerial(value);
    if (
      field === "areaassignmentsection" && value &&
      !getActiveDropdownValues(
        "areaassignmentsection",
        options.areaAssignments,
        { options: customOptions, hiddenOptions },
      ).some((option) =>
        option.trim().toUpperCase() === value.trim().toUpperCase()
      )
    ) {
      throw new HttpError(400, "Choose an area assignment from the available list.");
    }
    if (
      field === "position" && value &&
      !getActiveDropdownValues(
        "position",
        options.positions,
        { options: customOptions, hiddenOptions },
      ).some((option) =>
        option.trim().toUpperCase() === value.trim().toUpperCase()
      )
    ) {
      throw new HttpError(400, "Choose a position from the available list.");
    }
    return { field, value: value.toUpperCase() };
  });
}

function userEnteredValue(change: EditableChange) {
  if (manningDateFields.has(change.field) && change.value) {
    return { numberValue: googleDateSerial(change.value) };
  }
  return { stringValue: change.value };
}

function googleCellData(change: EditableChange): Record<string, unknown> {
  const cell: Record<string, unknown> = {
    userEnteredValue: userEnteredValue(change),
  };
  if (manningDateFields.has(change.field) && change.value) {
    cell.userEnteredFormat = {
      numberFormat: { type: "DATE", pattern: dashboardDateNumberFormat },
    };
  }
  return cell;
}

function googleCellFields(change: EditableChange): string {
  return manningDateFields.has(change.field) && change.value
    ? "userEnteredValue,userEnteredFormat.numberFormat"
    : "userEnteredValue";
}

function isWritableSheetName(sheetName: string): boolean {
  const normalized = sheetName.toLowerCase().replace(/[^a-z0-9]/g, "");
  return normalized === "manning" || normalized === "manningsheet";
}

const dashboardSpreadsheetMetadataCache = new Map<
  string,
  {
    expiresAt: number;
    metadata?: SheetMetadata;
    pending?: Promise<SheetMetadata>;
  }
>();

async function getDashboardSpreadsheet(
  spreadsheetId: string,
): Promise<SheetMetadata> {
  const cached = dashboardSpreadsheetMetadataCache.get(spreadsheetId);
  if (cached?.metadata && cached.expiresAt > Date.now()) {
    return cached.metadata;
  }
  if (cached?.pending) return await cached.pending;

  const pending = googleApi(
    spreadsheetMetadataPath(spreadsheetId),
  ).then((metadata) => metadata as SheetMetadata);
  dashboardSpreadsheetMetadataCache.set(spreadsheetId, {
    expiresAt: 0,
    pending,
  });
  try {
    const metadata = await pending;
    dashboardSpreadsheetMetadataCache.set(spreadsheetId, {
      expiresAt: Date.now() + 30_000,
      metadata,
    });
    return metadata;
  } catch (error) {
    dashboardSpreadsheetMetadataCache.delete(spreadsheetId);
    throw error;
  }
}

async function getAttendanceUpdateSpreadsheet(
  spreadsheetId: string,
): Promise<SheetMetadata> {
  return await getDashboardSpreadsheet(spreadsheetId);
}

function findSheet(metadata: SheetMetadata, sheetName: string) {
  const sheet = metadata.sheets?.find((item) =>
    item.properties?.title === sheetName
  );
  if (!sheet?.properties || typeof sheet.properties.sheetId !== "number") {
    throw new HttpError(
      400,
      "That sheet tab is not part of your assigned spreadsheet.",
    );
  }
  return sheet.properties;
}

function replaceAttendanceSheetId(
  value: unknown,
  sourceSheetId: number,
  destinationSheetId: number,
): unknown {
  if (Array.isArray(value)) {
    return value.map((item) =>
      replaceAttendanceSheetId(item, sourceSheetId, destinationSheetId)
    );
  }
  if (value && typeof value === "object") {
    return Object.fromEntries(
      Object.entries(value as Record<string, unknown>).map(([key, item]) => [
        key,
        key === "sheetId" && item === sourceSheetId
          ? destinationSheetId
          : replaceAttendanceSheetId(
            item,
            sourceSheetId,
            destinationSheetId,
          ),
      ]),
    );
  }
  return value;
}

async function updateAttendanceSheetCopies(
  spreadsheetId: string,
  spreadsheetName: string,
  sheetName: string,
  sourceSheetId: number,
  requests: Record<string, unknown>[],
) {
  const isSynchronizedTab =
    attendanceSyncSheetNames.has(normalizeHeader(sheetName)) &&
    attendanceSyncSpreadsheetNames.some((name) =>
      normalizeHeader(name) === normalizeHeader(spreadsheetName)
    );
  if (!isSynchronizedTab) {
    return await googleApi(
      `spreadsheets/${encodeURIComponent(spreadsheetId)}:batchUpdate`,
      { method: "POST", body: JSON.stringify({ requests }) },
    );
  }

  const { data: assignments, error } = await adminClient
    .from("user_dashboards")
    .select("spreadsheet_id, spreadsheet_name");
  if (error || !assignments) {
    throw new HttpError(
      500,
      "The attendance edit was not saved because the shared spreadsheet list could not be loaded.",
    );
  }

  const targetSpreadsheets = attendanceSyncSpreadsheetNames.map((name) => {
    const ids = [...new Set(assignments
      .filter((assignment) =>
        normalizeHeader(assignment.spreadsheet_name) === normalizeHeader(name)
      )
      .map((assignment) => assignment.spreadsheet_id))];
    if (ids.length !== 1) {
      throw new HttpError(
        500,
        `The attendance edit was not saved because "${name}" does not resolve to exactly one assigned spreadsheet.`,
      );
    }
    return { name, id: ids[0] };
  });

  const destinationSheets: Array<{
    name: string;
    id: string;
    sheetId: number;
  }> = [];
  for (const destination of targetSpreadsheets) {
    const metadata = await getDashboardSpreadsheet(destination.id);
    const properties = findSheet(metadata, sheetName);
    destinationSheets.push({
      ...destination,
      sheetId: properties.sheetId,
    });
  }

  const sourceResult = await googleApi(
    `spreadsheets/${encodeURIComponent(spreadsheetId)}:batchUpdate`,
    { method: "POST", body: JSON.stringify({ requests }) },
  );
  for (const destination of destinationSheets) {
    if (destination.id === spreadsheetId) continue;
    const destinationRequests = replaceAttendanceSheetId(
      requests,
      sourceSheetId,
      destination.sheetId,
    ) as Record<string, unknown>[];
    try {
      await googleApi(
        `spreadsheets/${encodeURIComponent(destination.id)}:batchUpdate`,
        {
          method: "POST",
          body: JSON.stringify({ requests: destinationRequests }),
        },
      );
    } catch (error) {
      const details = error instanceof Error
        ? error.message
        : "Google Sheets rejected the update.";
      throw new HttpError(
        502,
        `The edit was saved to "${spreadsheetName}", but synchronization failed for "${destination.name}". The copies may now differ; contact a master admin before repeating row additions or deletions. ${details}`,
      );
    }
  }
  return sourceResult;
}

function countMasterlistStatusValues(
  values: unknown,
  columnIndex = 0,
): {
  active: number;
  inactive: number;
} {
  const rows = Array.isArray(values) ? values : [];
  return rows.reduce((counts, row) => {
    const status = String(
      Array.isArray(row) ? row[columnIndex] ?? "" : row ?? "",
    )
      .trim()
      .toUpperCase();
    if (status === "ACTIVE") counts.active += 1;
    else if (status === "SEPARATED") counts.inactive += 1;
    return counts;
  }, { active: 0, inactive: 0 });
}

async function getEmployeeTable(
  spreadsheetId: string,
  sheetName: string,
  rangeSuffix = "A1:Z",
): Promise<EmployeeTable> {
  const range = sheetRange(sheetName, rangeSuffix);
  const result = await googleApi(
    `spreadsheets/${encodeURIComponent(spreadsheetId)}/values/${range}`,
  );
  const values: unknown[][] = Array.isArray(result.values)
    ? result.values
    : [];
  const candidates: Array<{ rowIndex: number; columnIndex: number }> = [];
  for (let rowIndex = 0; rowIndex < Math.min(values.length, 50); rowIndex++) {
    const row = values[rowIndex] || [];
    const empCodeColumns = row
      .map((cell, index) => normalizeHeader(cell) === "empcode" ? index : -1)
      .filter((index) => index >= 0);
    const distinctHeaders = new Set(row.map(normalizeHeader).filter(Boolean));
    if (empCodeColumns.length === 1 && distinctHeaders.size >= 2) {
      candidates.push({ rowIndex, columnIndex: empCodeColumns[0] });
    }
  }
  if (candidates.length !== 1) {
    throw new HttpError(
      400,
      "Could not uniquely locate the EMPCODE header in the first 50 rows.",
    );
  }
  const { rowIndex: headerRowIndex, columnIndex: empCodeColumnIndex } =
    candidates[0];
  const headers = (values[headerRowIndex] || []).map((cell) =>
    String(cell ?? "").trim()
  );
  while (headers.length && !headers[headers.length - 1]) headers.pop();
  return { values, headerRowIndex, headers, empCodeColumnIndex };
}

function normalizeRecordRow(row: unknown[]): string[] {
  const normalized = row.map((value) => String(value ?? ""));
  while (normalized.length && !normalized[normalized.length - 1]) {
    normalized.pop();
  }
  return normalized;
}

function parseRecordSnapshot(value: unknown): string[] {
  if (!Array.isArray(value) || value.length < 1 || value.length > 100) {
    throw new HttpError(400, "Refresh the table and select the record again.");
  }
  let totalLength = 0;
  const snapshot = value.map((cell) => {
    if (
      cell !== null &&
      typeof cell !== "string" &&
      typeof cell !== "number" &&
      typeof cell !== "boolean"
    ) {
      throw new HttpError(400, "The selected record identity is invalid.");
    }
    const text = String(cell ?? "");
    totalLength += text.length;
    if (text.length > 20_000 || totalLength > 50_000) {
      throw new HttpError(400, "The selected record identity is too large.");
    }
    return text;
  });
  return normalizeRecordRow(snapshot);
}

function findUniqueRecordRowIndex(
  values: unknown[][],
  headerRowIndex: number,
  identityColumnIndex: number,
  identityValue: string,
  recordSnapshot: string[],
  recordLabel: string,
): number {
  const expectedIdentity = identityValue.trim().toUpperCase();
  const expectedRow = normalizeRecordRow(recordSnapshot);
  const matches: number[] = [];
  for (let rowIndex = headerRowIndex + 1; rowIndex < values.length; rowIndex++) {
    const row = Array.isArray(values[rowIndex]) ? values[rowIndex] : [];
    if (
      String(row[identityColumnIndex] ?? "").trim().toUpperCase() !==
        expectedIdentity
    ) continue;
    const candidate = normalizeRecordRow(row);
    if (
      candidate.length === expectedRow.length &&
      candidate.every((value, index) => value === expectedRow[index])
    ) {
      matches.push(rowIndex);
    }
  }
  if (matches.length === 0) {
    throw new HttpError(
      409,
      `This ${recordLabel} has changed. Refresh the table and select it again.`,
    );
  }
  if (matches.length > 1) {
    throw new HttpError(
      409,
      `This ${recordLabel} matches multiple identical records. Ask an administrator to correct the duplicates before editing.`,
    );
  }
  return matches[0];
}

function getMasterlistHeaderIndexes(headers: string[]): Map<string, number> {
  const indexes = new Map<string, number>();
  headers.forEach((header, index) => {
    const field = normalizeHeader(header);
    if (!field) return;
    if (indexes.has(field)) {
      throw new HttpError(
        400,
        `The MASTERLIST TEMPLATE sheet has duplicate "${header}" headers.`,
      );
    }
    indexes.set(field, index);
  });
  for (const field of ["no", "empcode", "fullname"]) {
    if (!indexes.has(field)) {
      throw new HttpError(
        400,
        `The MASTERLIST TEMPLATE sheet must contain a ${field.toUpperCase()} column.`,
      );
    }
  }
  return indexes;
}

function getLeaveMonitoringColumnIndexes(table: EmployeeTable): Map<string, number> {
  const indexes = new Map<string, number>();
  for (const header of leaveMonitoringHeaders) {
    const field = normalizeHeader(header);
    const matches = table.headers
      .map((candidate, index) =>
        normalizeHeader(candidate) === field ? index : -1
      )
      .filter((index) => index >= 0);
    if (matches.length !== 1) {
      throw new HttpError(
        400,
        `The LEAVE MONITORING tab must contain exactly one "${header}" column.`,
      );
    }
    indexes.set(field, matches[0]);
  }
  return indexes;
}

async function findLeaveMonitoringEmployee(
  empCode: string,
  allowIncomplete = false,
): Promise<{
  found: boolean;
  employee: { fullname: string; sectionbldg: string; position: string };
  missingFields?: string[];
}> {
  const result = (await findLeaveMonitoringEmployees([empCode])).get(empCode);
  if (!result) {
    throw new HttpError(500, "Could not resolve the MASTERLIST TEMPLATE lookup.");
  }
  if (!result.found) {
    return {
      found: false,
      employee: { fullname: "", sectionbldg: "", position: "" },
    };
  }
  if (result.missingFields.length && !allowIncomplete) {
    throw new HttpError(
      400,
      `The MASTERLIST TEMPLATE row for "${empCode}" is missing FULLNAME, SECTION BLDG, or POSITION.`,
    );
  }
  return allowIncomplete
    ? result
    : { found: true, employee: result.employee };
}

async function findLeaveMonitoringEmployees(
  empCodes: string[],
): Promise<Map<string, {
  found: boolean;
  employee: { fullname: string; sectionbldg: string; position: string };
  missingFields: string[];
}>> {
  const table = await getEmployeeTable(
    mikaUploadSpreadsheetId,
    "MASTERLIST TEMPLATE",
    "A1:AQ10000",
  );
  const indexes = getMasterlistHeaderIndexes(table.headers);
  const findColumn = (aliases: string[], label: string): number => {
    for (const alias of aliases) {
      const normalizedAlias = normalizeHeader(alias);
      const matches = table.headers
        .map((header, index) =>
          normalizeHeader(header) === normalizedAlias ? index : -1
        )
        .filter((index) => index >= 0);
      if (matches.length > 1) {
        throw new HttpError(
          400,
          `The MASTERLIST TEMPLATE sheet has duplicate ${label} columns.`,
        );
      }
      if (matches.length === 1) return matches[0];
    }
    throw new HttpError(
      400,
      `The MASTERLIST TEMPLATE sheet must contain a ${label} column.`,
    );
  };
  const sectionIndex = findColumn(
    [
      "SECTION BLDG",
      "SECTION/BLDG",
      "AREA ASSIGNMENT/SECTION",
      "AREA ASSIGNMENT",
      "AREA",
      "SECTION",
    ],
    "SECTION BLDG",
  );
  const positionIndex = findColumn(["POSITION"], "POSITION");
  const fullnameIndex = indexes.get("fullname");
  if (fullnameIndex === undefined) {
    throw new HttpError(400, "The MASTERLIST TEMPLATE sheet needs a FULLNAME column.");
  }
  const requestedCodes = new Set(empCodes);
  const matchingRows = new Map<string, unknown[][]>();
  for (
    let rowIndex = table.headerRowIndex + 1;
    rowIndex < table.values.length;
    rowIndex++
  ) {
    const row = table.values[rowIndex] || [];
    const code = String(row[table.empCodeColumnIndex] ?? "").trim().toUpperCase();
    if (!requestedCodes.has(code)) continue;
    const matches = matchingRows.get(code);
    if (matches) matches.push(row);
    else matchingRows.set(code, [row]);
  }

  const employees = new Map<string, {
    found: boolean;
    employee: { fullname: string; sectionbldg: string; position: string };
    missingFields: string[];
  }>();
  for (const empCode of empCodes) {
    const matches = matchingRows.get(empCode) || [];
    if (!matches.length) {
      employees.set(empCode, {
        found: false,
        employee: { fullname: "", sectionbldg: "", position: "" },
        missingFields: [],
      });
      continue;
    }
    const employeeRecords = matches.map((row) => ({
      fullname: String(row[fullnameIndex] ?? "").trim(),
      sectionbldg: String(row[sectionIndex] ?? "").trim(),
      position: String(row[positionIndex] ?? "").trim(),
    }));
    const employee = employeeRecords.find((record) =>
      record.fullname && record.sectionbldg && record.position
    ) || employeeRecords[0];
    const missingFields = [
      ...(!employee.fullname ? ["FULLNAME"] : []),
      ...(!employee.sectionbldg ? ["SECTION BLDG"] : []),
      ...(!employee.position ? ["POSITION"] : []),
    ];
    employees.set(empCode, { found: true, employee, missingFields });
  }
  return employees;
}

function masterlistDateSerial(value: string): number {
  const match = /^(\d{4})-(\d{2})-(\d{2})$/.exec(value);
  if (!match) throw new HttpError(400, "Enter a valid date.");
  const year = Number(match[1]);
  const month = Number(match[2]);
  const day = Number(match[3]);
  const date = new Date(Date.UTC(year, month - 1, day));
  if (
    date.getUTCFullYear() !== year ||
    date.getUTCMonth() !== month - 1 ||
    date.getUTCDate() !== day
  ) {
    throw new HttpError(400, "Enter a valid date.");
  }
  return (date.getTime() - Date.UTC(1899, 11, 30)) / 86_400_000;
}

function masterlistSixMonthCutoffSerial(today: string): number {
  const match = /^(\d{4})-(\d{2})-(\d{2})$/.exec(today);
  if (!match) throw new HttpError(400, "Enter a valid current date.");
  masterlistDateSerial(today);
  const year = Number(match[1]);
  const month = Number(match[2]);
  const day = Number(match[3]);
  const cutoffMonth = new Date(Date.UTC(year, month - 1 - 6, 1));
  const cutoffYear = cutoffMonth.getUTCFullYear();
  const cutoffMonthIndex = cutoffMonth.getUTCMonth();
  const cutoffDay = Math.min(
    day,
    new Date(Date.UTC(cutoffYear, cutoffMonthIndex + 1, 0)).getUTCDate(),
  );
  return (Date.UTC(cutoffYear, cutoffMonthIndex, cutoffDay) -
    Date.UTC(1899, 11, 30)) / 86_400_000;
}

function isMasterlistDateField(field: string): boolean {
  return field.includes("date") ||
    ["birthday", "birthdate", "dob", "dbirth", "dreg", "lastday"].includes(field);
}

function headerColumnIndex(table: EmployeeTable, field: string): number {
  const matches = table.headers
    .map((header, index) =>
      normalizeEditableHeader(header) === field ? index : -1
    )
    .filter((index) => index >= 0);
  if (matches.length !== 1) {
    throw new HttpError(
      400,
      `The MANNING tab must contain exactly one ${field.toUpperCase()} column.`,
    );
  }
  return matches[0];
}

function matchingEmployeeRows(
  table: EmployeeTable,
  empCode: string,
): number[] {
  const normalizedCode = empCode.trim().toUpperCase();
  const matches: number[] = [];
  for (
    let rowIndex = table.headerRowIndex + 1;
    rowIndex < table.values.length;
    rowIndex++
  ) {
    const value = String(
      (table.values[rowIndex] || [])[table.empCodeColumnIndex] ?? "",
    ).trim();
    if (value && value.toUpperCase() === normalizedCode) {
      matches.push(rowIndex);
    }
  }
  return matches;
}

function uniqueEmployeeRow(table: EmployeeTable, empCode: string): number {
  const matches = matchingEmployeeRows(table, empCode);
  if (!matches.length) {
    throw new HttpError(404, "No row was found for that EMPCODE.");
  }
  if (matches.length !== 1) {
    throw new HttpError(
      409,
      "That EMPCODE appears more than once. Correct the duplicate codes before editing this employee.",
    );
  }
  return matches[0];
}

function hasCellData(value: unknown): boolean {
  if (value === null || value === undefined) return false;
  return String(value).trim() !== "";
}

function findAttendanceHeader(values: unknown[][]): {
  rowNumber: number;
  empCodeColumnIndex: number;
} {
  const candidates: Array<{ rowNumber: number; empCodeColumnIndex: number }> = [];
  for (let rowIndex = 0; rowIndex < Math.min(values.length, 50); rowIndex++) {
    const row = values[rowIndex] || [];
    const empCodeColumns = row
      .map((cell, index) =>
        ["empcode", "employeecode", "emploc"].includes(normalizeHeader(cell))
          ? index
          : -1
      )
      .filter((index) => index >= 0);
    const hasShiftHeader = row.some((cell) =>
      normalizeHeader(cell) === "shift"
    );
    const hasDateHeader = row.some((cell, index) =>
      index >= 5 && hasDateValue(cell)
    );
    if (
      empCodeColumns.length === 1 && empCodeColumns[0] < 23 &&
      (hasShiftHeader || hasDateHeader)
    ) {
      candidates.push({
        rowNumber: rowIndex + 1,
        empCodeColumnIndex: empCodeColumns[0],
      });
    }
  }
  if (candidates.length === 1) return candidates[0];
  throw new HttpError(
    400,
    "Could not uniquely locate the EMPCODE and SHIFT/attendance columns in the first 50 rows.",
  );
}

function spreadsheetColumnName(columnIndex: number): string {
  let value = columnIndex + 1;
  let name = "";
  while (value > 0) {
    const remainder = (value - 1) % 26;
    name = String.fromCharCode(65 + remainder) + name;
    value = Math.floor((value - 1) / 26);
  }
  return name;
}

function nextAvailableRowIndex(table: EmployeeTable): number {
  for (let index = table.values.length - 1; index > table.headerRowIndex; index--) {
    if ((table.values[index] || []).some(hasCellData)) return index + 1;
  }
  return table.headerRowIndex + 1;
}

function hasDateValue(value: unknown): boolean {
  if (typeof value === "number") return Number.isFinite(value);
  if (typeof value !== "string") return false;
  const text = value.trim();
  if (!text) return false;

  const isValidDate = (year: number, month: number, day: number) => {
    const date = new Date(Date.UTC(year, month - 1, day));
    return date.getUTCFullYear() === year &&
      date.getUTCMonth() === month - 1 &&
      date.getUTCDate() === day;
  };
  const isoDate = text.match(/^(\d{4})-(\d{1,2})-(\d{1,2})$/);
  if (isoDate) {
    return isValidDate(Number(isoDate[1]), Number(isoDate[2]), Number(isoDate[3]));
  }
  const localeDate = text.match(/^(\d{1,2})[/-](\d{1,2})[/-](\d{2,4})$/);
  if (localeDate) {
    const first = Number(localeDate[1]);
    const second = Number(localeDate[2]);
    const parsedYear = Number(localeDate[3]);
    const year = parsedYear < 100 ? parsedYear + 2000 : parsedYear;
    return isValidDate(year, first, second) ||
      isValidDate(year, second, first);
  }
  return !Number.isNaN(Date.parse(text));
}

function attendanceHeaderDateSerial(value: unknown): number | null {
  if (typeof value === "number" && Number.isFinite(value)) {
    return Math.floor(value);
  }
  if (typeof value !== "string") return null;

  const text = value.trim();
  const toSerial = (year: number, month: number, day: number) => {
    const date = new Date(Date.UTC(year, month - 1, day));
    if (
      date.getUTCFullYear() !== year ||
      date.getUTCMonth() !== month - 1 ||
      date.getUTCDate() !== day
    ) {
      return null;
    }
    return (date.getTime() - Date.UTC(1899, 11, 30)) / 86_400_000;
  };
  const isoDate = /^(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})$/.exec(text);
  if (isoDate) {
    return toSerial(Number(isoDate[1]), Number(isoDate[2]), Number(isoDate[3]));
  }

  const localeDate = /^(\d{1,2})[/-](\d{1,2})[/-](\d{4})$/.exec(text);
  if (localeDate) {
    const first = Number(localeDate[1]);
    const second = Number(localeDate[2]);
    const year = Number(localeDate[3]);
    return first > 12
      ? toSerial(year, second, first)
      : toSerial(year, first, second);
  }

  const monthNames = [
    "january",
    "february",
    "march",
    "april",
    "may",
    "june",
    "july",
    "august",
    "september",
    "october",
    "november",
    "december",
  ];
  let namedDate = /^([a-z]+)[\s,./-]+(\d{1,2}),?[\s,./-]+(\d{4})(?:$|\s.*)/i
    .exec(text);
  if (!namedDate) {
    namedDate = /^(\d{1,2})[\s,./-]+([a-z]+),?[\s,./-]+(\d{4})(?:$|\s.*)/i
      .exec(text);
  }
  if (!namedDate) return null;

  const monthName = (
    /^[a-z]/i.test(namedDate[1]) ? namedDate[1] : namedDate[2]
  ).toLowerCase();
  const month = monthNames.findIndex((name) =>
    monthName.length >= 3 && name.startsWith(monthName)
  ) + 1;
  const day = Number(/^[a-z]/i.test(namedDate[1]) ? namedDate[2] : namedDate[1]);
  const year = Number(namedDate[3]);
  return month ? toSerial(year, month, day) : null;
}

function inactiveTransferColumnIndexes(table: EmployeeTable) {
  const findUniqueColumn = (matches: boolean[]) => {
    const indexes = matches
      .map((matchesHeader, index) => matchesHeader ? index : -1)
      .filter((index) => index >= 0);
    return indexes.length === 1 ? indexes[0] : -1;
  };
  return {
    status: findUniqueColumn(table.headers.map((header) =>
      normalizeHeader(header) === "status"
    )),
    lastDay: findUniqueColumn(table.headers.map((header) =>
      normalizeHeader(header) === "lastday"
    )),
    percentage: findUniqueColumn(table.headers.map((header) =>
      String(header).trim() === "%"
    )),
    transferStatus: findUniqueColumn(table.headers.map((header) =>
      normalizeHeader(header) === "transferstatus"
    )),
    coordinatorRemarks: findUniqueColumn(table.headers.map((header) =>
      normalizeHeader(header) === "coorremarks"
    )),
  };
}

function inactiveTransferRequirements(
  row: unknown[],
  columns: ReturnType<typeof inactiveTransferColumnIndexes>,
): string[] {
  const missing: string[] = [];
  if (columns.status < 0) missing.push("STATUS column");
  else {
    const status = String(row[columns.status] ?? "").trim().toLowerCase();
    if (status !== "inactive" && status !== "awol") {
      missing.push("STATUS must be INACTIVE or AWOL");
    }
  }
  if (columns.lastDay < 0) missing.push("LAST DAY column");
  else if (!hasDateValue(row[columns.lastDay])) missing.push("LAST DAY date");
  if (columns.percentage < 0) missing.push("% column");
  if (columns.transferStatus < 0) missing.push("TRANSFER STATUS column");
  else if (!hasCellData(row[columns.transferStatus])) {
    missing.push("TRANSFER STATUS value");
  }
  if (columns.coordinatorRemarks < 0) missing.push("COOR REMARKS column");
  else if (!hasCellData(row[columns.coordinatorRemarks])) {
    missing.push("COOR REMARKS value");
  }
  return missing;
}

function evaluateTransferEligibility(table: EmployeeTable, empCode: string) {
  const rowIndex = uniqueEmployeeRow(table, empCode);
  const row = table.values[rowIndex] || [];
  const columns = inactiveTransferColumnIndexes(table);
  return {
    rowIndex,
    requirements: inactiveTransferRequirements(row, columns),
  };
}

async function waitForFormulaTransferValues(
  spreadsheetId: string,
  sheetName: string,
  empCode: string,
  initialTable: EmployeeTable,
  forceRefresh: boolean,
): Promise<{
  table: EmployeeTable;
  rowIndex: number;
  requirements: string[];
}> {
  const formulaRequirements = new Set([
    "TRANSFER STATUS value",
    "COOR REMARKS value",
  ]);
  const retryDelays = [250, 500, 750];
  let table = initialTable;
  let eligibility = evaluateTransferEligibility(table, empCode);
  for (let attempt = 0; attempt < retryDelays.length; attempt++) {
    const formulaValuesMissing = eligibility.requirements.some((requirement) =>
      formulaRequirements.has(requirement)
    );
    if (attempt > 0 && !formulaValuesMissing) break;
    if (attempt === 0 && !forceRefresh && !formulaValuesMissing) break;
    const delay = retryDelays[attempt];
    await new Promise<void>((resolve) => setTimeout(resolve, delay));
    table = await getEmployeeTable(spreadsheetId, sheetName);
    eligibility = evaluateTransferEligibility(table, empCode);
  }
  return { table, ...eligibility };
}

function transferHeaderKey(header: string): string {
  const value = String(header ?? "").trim();
  return value === "%" ? "percentage" : normalizeHeader(value);
}

function transferColumnMappings(
  sourceHeaders: string[],
  destinationHeaders: string[],
): Array<{ sourceIndex: number; destinationIndex: number }> {
  const destinationIndexes = new Map<string, number>();
  destinationHeaders.forEach((header, index) => {
    const key = transferHeaderKey(header);
    if (!key) return;
    destinationIndexes.set(key, destinationIndexes.has(key) ? -1 : index);
  });

  const sourceKeys = new Set<string>();
  return sourceHeaders.map((header, sourceIndex) => {
    const key = transferHeaderKey(header);
    if (!key) {
      if (
        sourceHeaders.length === destinationHeaders.length &&
        !transferHeaderKey(destinationHeaders[sourceIndex])
      ) {
        return { sourceIndex, destinationIndex: sourceIndex };
      }
      throw new HttpError(
        400,
        "A MANNING column has no matching header in INACTIVE.",
      );
    }
    if (sourceKeys.has(key)) {
      throw new HttpError(
        400,
        `The MANNING sheet has duplicate "${header}" columns.`,
      );
    }
    sourceKeys.add(key);
    const destinationIndex = destinationIndexes.get(key);
    if (destinationIndex === undefined || destinationIndex < 0) {
      throw new HttpError(
        400,
        `Could not uniquely match the "${header}" column in INACTIVE.`,
      );
    }
    return { sourceIndex, destinationIndex };
  });
}

async function getDropdownOptions(
  spreadsheetName: string,
): Promise<DropdownOptions> {
  const areaAssignments =
    areaAssignmentsBySpreadsheetName[normalizeHeader(spreadsheetName)];
  if (!areaAssignments) {
    throw new HttpError(
      400,
      `No area-assignment choices are configured for the spreadsheet "${spreadsheetName}".`,
    );
  }
  try {
    const positionResult = await googleApi(
      `spreadsheets/${
        encodeURIComponent(lookupSpreadsheetId)
      }/values/${sheetRange("DATA", "A3:A")}`,
    );
    const toUniqueOptions = (values: unknown): string[] => {
      if (!Array.isArray(values)) return [];
      return [...new Set(values.flatMap((row) => {
        if (!Array.isArray(row) || row[0] === null || row[0] === undefined) return [];
        const value = String(row[0]).trim();
        return value ? [value] : [];
      }))];
    };
    return {
      areaAssignments,
      positions: toUniqueOptions(positionResult.values),
    };
  } catch (error) {
    const message = error instanceof Error
      ? error.message
      : "Could not read the reference spreadsheet.";
    throw new HttpError(
      502,
      `Could not load dropdown values from the reference spreadsheet. Make sure the Google service account can access it. ${message}`,
    );
  }
}

async function getDashboardRequestUser(request: Request) {
  const serviceRoleKey = Deno.env.get("SUPABASE_SERVICE_ROLE_KEY");
  const authorization = request.headers.get("Authorization");
  const workerSecret = request.headers.get("x-madam-queue-worker");
  const workerUserId = request.headers.get("x-madam-queue-user-id");
  if (
    serviceRoleKey &&
    authorization === `Bearer ${serviceRoleKey}` &&
    workerSecret === serviceRoleKey &&
    workerUserId
  ) {
    const { data: userData, error: userError } = await adminClient.auth.admin
      .getUserById(workerUserId);
    if (userError || !userData.user) {
      throw new HttpError(401, "The queued edit owner is unavailable.");
    }
    const { data: profile, error: profileError } = await adminClient
      .from("profiles")
      .select("id, username, role, must_change_password")
      .eq("id", userData.user.id)
      .single();
    if (profileError || !profile) {
      throw new HttpError(403, "The queued edit owner profile is unavailable.");
    }
    return { user: userData.user, profile };
  }
  return await requireUser(request);
}

function scheduleDashboardEditWorker(): void {
  const supabaseUrl = Deno.env.get("SUPABASE_URL");
  const serviceRoleKey = Deno.env.get("SUPABASE_SERVICE_ROLE_KEY");
  if (!supabaseUrl || !serviceRoleKey) {
    console.error("Could not wake the dashboard edit worker: Supabase secrets are missing.");
    return;
  }

  const task = fetch(`${supabaseUrl}/functions/v1/dashboard-edit-worker`, {
    method: "POST",
    headers: {
      Authorization: `Bearer ${serviceRoleKey}`,
      "Content-Type": "application/json",
      "x-madam-queue-worker": serviceRoleKey,
    },
    body: "{}",
  }).then(async (response) => {
    if (!response.ok) {
      console.error(
        "Could not wake the dashboard edit worker:",
        response.status,
        await response.text(),
      );
    }
  }).catch((error) => {
    console.error("Could not reach the dashboard edit worker:", error);
  });

  const runtime = globalThis as typeof globalThis & {
    EdgeRuntime?: { waitUntil: (promise: Promise<unknown>) => void };
  };
  if (runtime.EdgeRuntime?.waitUntil) {
    runtime.EdgeRuntime.waitUntil(task);
  } else {
    void task;
  }
}

Deno.serve(async (request: Request) => {
  if (request.method === "OPTIONS") {
    return new Response("ok", { headers: corsHeaders });
  }
  if (request.method !== "POST") {
    return jsonResponse({ error: "Method not allowed." }, 405);
  }

  try {
    const { user, profile } = await getDashboardRequestUser(request);
    if (profile.must_change_password) {
      throw new HttpError(
        403,
        "Change your temporary password before using the dashboard.",
      );
    }

    const body = await readJson(request);
    const action = typeof body.action === "string" ? body.action : "";
    if (action === "leaveApprovalNotifications") {
      if (profile.role !== "master_admin") {
        throw new HttpError(
          403,
          "Only a master administrator can access leave approval notifications.",
        );
      }
      const { data: notifications, error, count } = await adminClient
        .from("leave_approval_notifications")
        .select(
          "id, source_spreadsheet_id, source_sheet_name, sheet_row_number, employee_code, employee_name, leave_type, leave_start, created_at",
          { count: "exact" },
        )
        .eq("admin_user_id", user.id)
        .order("created_at", { ascending: false })
        .limit(100);
      if (error) {
        throw new HttpError(500, "Could not load leave approval notifications.");
      }
      return jsonResponse({
        notifications: notifications || [],
        pendingCount: count || 0,
      });
    }
    if (action === "dashboardEditEnqueue") {
      const editAction = typeof body.editAction === "string"
        ? body.editAction
        : "";
      const category = typeof body.category === "string"
        ? body.category.trim()
        : "";
      const spreadsheetId = typeof body.spreadsheetId === "string"
        ? body.spreadsheetId.trim()
        : "";
      const editPayload = body.editPayload;
      if (!queuedEditActions.has(editAction)) {
        throw new HttpError(400, "This edit cannot be placed in the retry queue.");
      }
      if (
        !category ||
        !spreadsheetId ||
        !editPayload ||
        typeof editPayload !== "object" ||
        Array.isArray(editPayload) ||
        JSON.stringify(editPayload).length > 100_000
      ) {
        throw new HttpError(400, "The queued dashboard edit is invalid or too large.");
      }
      const { data: assignment, error: assignmentError } = await adminClient
        .from("user_dashboards")
        .select("spreadsheet_id")
        .eq("user_id", user.id)
        .eq("category", category)
        .eq("spreadsheet_id", spreadsheetId)
        .maybeSingle();
      if (assignmentError) {
        throw new HttpError(500, "Could not verify the dashboard assignment.");
      }
      if (!assignment) {
        throw new HttpError(403, "This spreadsheet is not assigned to your account.");
      }

      const { data: queueItem, error: queueError } = await adminClient
        .from("dashboard_edit_queue")
        .insert({
          user_id: user.id,
          action: editAction,
          category,
          spreadsheet_id: spreadsheetId,
          payload: editPayload,
        })
        .select("id")
        .single();
      if (queueError || !queueItem) {
        throw new HttpError(500, "Could not queue the dashboard edit.");
      }
      scheduleDashboardEditWorker();
      return jsonResponse({ queued: true, queueId: queueItem.id });
    }
    if (action === "dashboardEditQueueStatus") {
      const queueId = typeof body.queueId === "string" ? body.queueId : "";
      if (!/^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i.test(queueId)) {
        throw new HttpError(400, "Choose a valid queued edit.");
      }
      const { data: queueItem, error: queueError } = await adminClient
        .from("dashboard_edit_queue")
        .select("id, status, result, last_error, next_attempt_at, locked_until")
        .eq("id", queueId)
        .eq("user_id", user.id)
        .maybeSingle();
      if (queueError) {
        throw new HttpError(500, "Could not check the queued dashboard edit.");
      }
      if (!queueItem) {
        throw new HttpError(404, "The queued dashboard edit could not be found.");
      }
      if (
        (queueItem.status === "queued" &&
          Date.parse(queueItem.next_attempt_at) <= Date.now()) ||
        (queueItem.status === "processing" &&
          queueItem.locked_until &&
          Date.parse(queueItem.locked_until) <= Date.now())
      ) scheduleDashboardEditWorker();
      return jsonResponse({
        queueId: queueItem.id,
        status: queueItem.status,
        result: queueItem.result,
        error: queueItem.last_error,
        nextAttemptAt: queueItem.next_attempt_at,
      });
    }
    if (action === "dashboardEditQueueWake") {
      const { data: failedItems, error: failedItemsError } = await adminClient
        .from("dashboard_edit_queue")
        .select("id, last_error")
        .eq("user_id", user.id)
        .eq("status", "failed")
        .is("notified_at", null)
        .order("created_at", { ascending: false })
        .limit(5);
      if (failedItemsError) {
        throw new HttpError(500, "Could not check for failed queued edits.");
      }
      const { data: pendingItems, error: pendingItemsError } = await adminClient
        .from("dashboard_edit_queue")
        .select("id")
        .eq("user_id", user.id)
        .in("status", ["queued", "processing"])
        .order("created_at", { ascending: true })
        .limit(1000);
      if (pendingItemsError) {
        throw new HttpError(500, "Could not resume pending queued edits.");
      }
      if (failedItems?.length) {
        const { error: notificationError } = await adminClient
          .from("dashboard_edit_queue")
          .update({ notified_at: new Date().toISOString() })
          .in("id", failedItems.map((item) => item.id))
          .eq("user_id", user.id);
        if (notificationError) {
          throw new HttpError(500, "Could not mark failed queued edits as noticed.");
        }
      }
      scheduleDashboardEditWorker();
      return jsonResponse({
        waking: true,
        failedCount: failedItems?.length || 0,
        lastError: failedItems?.[0]?.last_error || "",
        pendingQueueIds: (pendingItems || []).map((item) => item.id),
      });
    }
    if (action === "manningSummaryLoad") {
      const { data, error } = await adminClient
        .from("shared_manning_summaries")
        .select("summary")
        .eq("user_id", user.id)
        .maybeSingle();
      if (error) {
        throw new HttpError(500, "Could not load the shared Manning summary.");
      }
      return jsonResponse({ summary: data?.summary || {} });
    }
    if (action === "manningSummarySave") {
      const summary = validateManningSummary(body.summary);
      if (JSON.stringify(summary).length > 100_000) {
        throw new HttpError(400, "The shared Manning summary is too large.");
      }
      const { error } = await adminClient
        .from("shared_manning_summaries")
        .upsert({
          user_id: user.id,
          summary,
          updated_at: new Date().toISOString(),
        }, { onConflict: "user_id" });
      if (error) {
        throw new HttpError(500, "Could not save the shared Manning summary.");
      }
      return jsonResponse({ saved: true });
    }
    const { data: assignments, error: assignmentError } = await adminClient
      .from("user_dashboards")
      .select("category, spreadsheet_id, spreadsheet_name, sheet_name, allowed_sheets")
      .eq("user_id", user.id);
    if (assignmentError) {
      throw new HttpError(500, "Could not load your dashboard assignments.");
    }
    const requestedCategory = typeof body.category === "string"
      ? body.category.trim()
      : "";
    const requestedSpreadsheetId = typeof body.spreadsheetId === "string"
      ? body.spreadsheetId.trim()
      : "";
    const categoryAssignments = requestedCategory
      ? (assignments || []).filter((item) => item.category === requestedCategory)
      : assignments || [];
    let assignment = requestedSpreadsheetId
      ? categoryAssignments.find((item) =>
        item.spreadsheet_id === requestedSpreadsheetId
      )
      : categoryAssignments.length === 1
      ? categoryAssignments[0]
      : null;
    if (!assignment && !requestedCategory && !requestedSpreadsheetId) {
      assignment = assignments?.length === 1 ? assignments[0] : null;
    }
    if (!assignment) {
      throw new HttpError(
        403,
        "No matching spreadsheet is assigned for the selected dashboard.",
      );
    }
    if (
      requestedSpreadsheetId &&
      requestedSpreadsheetId !== assignment.spreadsheet_id
    ) {
      throw new HttpError(
        403,
        "You can only access the spreadsheet assigned to your account.",
      );
    }
    if (
      ![
        "metadata",
        "values",
        "attendanceValuesBatch",
        "manningSectionSummaryValues",
        "mfrValuesBatch",
        "options",
        "dropdownOptions",
        "dropdownOptionAdd",
        "dropdownOptionDelete",
        "append",
        "update",
        "delete",
        "plantillaRowAppend",
        "plantillaRowUpdate",
        "plantillaRowDelete",
        "attendanceRelieverRowAppend",
        "attendanceRelieverRowUpdate",
        "attendanceRelieverRowDelete",
        "attendanceCellUpdate",
        "tardinessRowUpdate",
        "tardinessRowAppend",
        "tardinessRowsImport",
        "monitoringRowsImport",
        "tardinessArchiveCreate",
        "attendanceArchiveCreate",
        "attendanceArchiveList",
        "attendanceArchiveValues",
        "tardinessArchiveList",
        "tardinessArchiveValues",
        "absentArchiveCreate",
        "absentMonitoringSync",
        "absentDetailsList",
        "absentDetailsUpdate",
        "absentRowAppend",
        "idrRowAppend",
        "idrRowUpdate",
        "momCellUpdate",
        "momAppend",
        "momAdvance",
        "tardinessEmployeeLookup",
        "tardinessEmployeesLookup",
        "leaveEmployeeLookup",
        "leaveRowAppend",
        "leaveRowUpdate",
        "leaveRowDelete",
        "masterlistFields",
        "masterlistRegularize",
        "masterlistRowAppend",
        "masterlistRowUpdate",
        "masterlistInactiveRowUpdate",
        "mikaDataReplace",
        "qualifyRecords",
        "qualifyManualData",
      ]
        .includes(action)
    ) {
      throw new HttpError(400, "Unsupported spreadsheet action.");
    }
    if (
      action === "dropdownOptions" ||
      action === "dropdownOptionAdd" ||
      action === "dropdownOptionDelete"
    ) {
      const category = normalizeHeader(assignment.category);
      const allowedFields = dashboardDropdownFields[category];
      if (!allowedFields) {
        if (action === "dropdownOptions") {
          return jsonResponse({ options: {} });
        }
        throw new HttpError(403, "Dropdown options are not enabled for this dashboard.");
      }
      if (action === "dropdownOptionAdd" || action === "dropdownOptionDelete") {
        const field = normalizeHeader(body.field);
        if (!allowedFields.has(field)) {
          throw new HttpError(400, "Choose a supported dropdown field.");
        }
        if (
          normalizeHeader(assignment.category) === "leavemonitoring" &&
          profile.role !== "master_admin" &&
          leaveMonitoringAdminFields.has(field)
        ) {
          throw new HttpError(
            403,
            "Only a master administrator can change leave approval or status options.",
          );
        }
        if (typeof body.value !== "string") {
          throw new HttpError(400, "Enter a dropdown option.");
        }
        const value = body.value.trim().replace(/\s+/g, " ").toUpperCase();
        if (!value || value.length > 200) {
          throw new HttpError(400, "Dropdown options must contain 1 to 200 characters.");
        }
        if (action === "dropdownOptionAdd") {
          await addDashboardDropdownOption(
            category,
            assignment.spreadsheet_id,
            field,
            value,
          );
        } else {
          await hideDashboardDropdownOption(
            category,
            assignment.spreadsheet_id,
            field,
            value,
          );
        }
        return jsonResponse({ field, value });
      }
      return jsonResponse(
        await getDashboardDropdownOptions(category, assignment.spreadsheet_id),
      );
    }
    if (
      action === "attendanceCellUpdate" &&
      normalizeHeader(assignment.category) !== "attendance"
    ) {
      throw new HttpError(
        403,
        "Attendance cell editing is only available in the ATTENDANCE dashboard.",
      );
    }
    if (
      action === "attendanceValuesBatch" &&
      normalizeHeader(assignment.category) !== "attendance"
    ) {
      throw new HttpError(
        403,
        "Attendance data can only be loaded from an assigned ATTENDANCE dashboard.",
      );
    }
    if (
      action === "mfrValuesBatch" &&
      !["manning", "dashboard2"].includes(
        normalizeHeader(assignment.category),
      )
    ) {
      throw new HttpError(
        403,
        "Daily Manning batch reads are only available for assigned Plantilla and Tardiness dashboards.",
      );
    }
    if (
      ["momCellUpdate", "momAppend", "momAdvance"].includes(action) &&
      normalizeHeader(assignment.category) !== "dashboard1"
    ) {
      throw new HttpError(
        403,
        "M.O.M editing is only available in the DASHBOARD 1 assignment.",
      );
    }
    if (action === "absentRowAppend") {
      throw new HttpError(
        403,
        "Absent Monitoring is read-only; update the A.STAT value in Attendance instead.",
      );
    }
    if (
      [
        "tardinessRowUpdate",
        "tardinessRowAppend",
        "tardinessRowsImport",
        "monitoringRowsImport",
      ].includes(action) &&
      normalizeHeader(assignment.category) !== "dashboard2"
    ) {
      throw new HttpError(
        403,
        "Monitoring entries can only be added or edited in the TARDINESS MONITORING dashboard.",
      );
    }
    if (
      action === "tardinessRowsImport" &&
      normalizeHeader(assignment.category) !== "dashboard2"
    ) {
      throw new HttpError(
        403,
        "Excel tardiness imports are only available in the TARDINESS MONITORING dashboard.",
      );
    }
    const assignmentCategory = normalizeHeader(assignment.category);
    if (
      ["tardinessArchiveList", "tardinessArchiveValues"].includes(action) &&
      !["dashboard2", "dashboard3"].includes(assignmentCategory)
    ) {
      throw new HttpError(
        403,
        "Monitoring archives are only available in TARDINESS or ABSENT MONITORING.",
      );
    }
    if (
      ["attendanceArchiveList", "attendanceArchiveValues"].includes(action) &&
      assignmentCategory !== "attendance"
    ) {
      throw new HttpError(
        403,
        "Attendance archives are only available in the ATTENDANCE dashboard.",
      );
    }
    if (
      [
        "tardinessArchiveList",
        "tardinessArchiveValues",
        "tardinessArchiveCreate",
        "attendanceArchiveList",
        "attendanceArchiveValues",
        "attendanceArchiveCreate",
        "absentArchiveCreate",
      ].includes(action) &&
      profile.role !== "master_admin"
    ) {
      throw new HttpError(
        403,
        "Only a master administrator can access monitoring archives.",
      );
    }
    if (
      action === "tardinessArchiveCreate" &&
      assignmentCategory !== "dashboard2"
    ) {
      throw new HttpError(
        403,
        "Tardiness backups are only available in the TARDINESS MONITORING dashboard.",
      );
    }
    if (
      action === "attendanceArchiveCreate" &&
      assignmentCategory !== "attendance"
    ) {
      throw new HttpError(
        403,
        "Attendance backups are only available in the ATTENDANCE dashboard.",
      );
    }
    if (
      action === "absentArchiveCreate" &&
      assignmentCategory !== "dashboard3"
    ) {
      throw new HttpError(
        403,
        "Absent backups are only available in the ABSENT MONITORING dashboard.",
      );
    }
    if (
      [
        "absentMonitoringSync",
        "absentDetailsList",
        "absentDetailsUpdate",
      ].includes(action) &&
      assignmentCategory !== "dashboard3"
    ) {
      throw new HttpError(
        403,
        "Absent details can only be accessed in the ABSENT MONITORING dashboard.",
      );
    }
    if (
      action === "tardinessArchiveCreate" &&
      profile.role !== "master_admin"
    ) {
      throw new HttpError(
        403,
        "Only a master administrator can back up and clear the tardiness table.",
      );
    }
    if (
      action === "attendanceArchiveCreate" &&
      profile.role !== "master_admin"
    ) {
      throw new HttpError(
        403,
        "Only a master administrator can back up and clear Attendance data.",
      );
    }
    if (
      action === "tardinessEmployeeLookup" &&
      !["dashboard2", "dashboard3", "dashboard5", "manning", "masterlist"].includes(
        normalizeHeader(assignment.category),
      )
    ) {
      throw new HttpError(
        403,
        "Employee lookup is not available in this dashboard.",
      );
    }
    if (
      action === "tardinessEmployeesLookup" &&
      normalizeHeader(assignment.category) !== "dashboard2"
    ) {
      throw new HttpError(
        403,
        "Bulk employee lookup is only available for TARDINESS MONITORING imports.",
      );
    }
    if (
      ["idrRowAppend", "idrRowUpdate"].includes(action) &&
      normalizeHeader(assignment.category) !== "dashboard5"
    ) {
      throw new HttpError(
        403,
        "IDR entries can only be added or updated in the Employee Disciplinary and Attendance Incident Reports dashboard.",
      );
    }
    if (
      [
        "plantillaRowAppend",
        "plantillaRowUpdate",
        "plantillaRowDelete",
      ].includes(action) &&
      normalizeHeader(assignment.category) !== "manning"
    ) {
      throw new HttpError(
        403,
        "PLANTILLA row editing is only available in the PLANTILLA dashboard.",
      );
    }
    if (
      action === "absentRowAppend" &&
      normalizeHeader(assignment.category) !== "dashboard3"
    ) {
      throw new HttpError(
        403,
        "Absent entries can only be added in the ABSENT MONITORING dashboard.",
      );
    }
    if (
      [
        "masterlistFields",
        "masterlistRegularize",
        "masterlistRowAppend",
        "masterlistRowUpdate",
        "masterlistInactiveRowUpdate",
        "mikaDataReplace",
      ].includes(action) &&
      normalizeHeader(assignment.category) !== "masterlist"
    ) {
      throw new HttpError(
        403,
        "Masterlist entries can only be added in the MASTERLIST dashboard.",
      );
    }
    if (
      [
        "leaveEmployeeLookup",
        "leaveRowAppend",
        "leaveRowUpdate",
        "leaveRowDelete",
      ].includes(action) &&
      normalizeHeader(assignment.category) !== "leavemonitoring"
    ) {
      throw new HttpError(
        403,
        "Leave entries can only be looked up or edited in the LEAVE MONITORING dashboard.",
      );
    }
    const spreadsheetId = assignment.spreadsheet_id;
    if (action === "absentMonitoringSync") {
      return jsonResponse(
        await syncAbsentMonitoringSpreadsheet(
          spreadsheetId,
          user.id,
          body.rows,
        ),
      );
    }
    if (action === "absentDetailsList") {
      const pageSize = 1000;
      const records = new Map<
        string,
        { employeeCode: string; date: string; values: Record<string, string> }
      >();
      for (let offset = 0;; offset += pageSize) {
        const { data, error } = await adminClient
          .from("absent_monitoring_details")
          .select("employee_code, absence_date, field, value")
          .eq("source_spreadsheet_id", spreadsheetId)
          .order("absence_date")
          .range(offset, offset + pageSize - 1);
        if (error) {
          console.error("Could not load saved absent details:", error);
          throw new HttpError(500, "Could not load saved Absent Monitoring details.");
        }
        for (const record of data || []) {
          const employeeCode = String(record.employee_code ?? "");
          const date = String(record.absence_date ?? "");
          const key = JSON.stringify([employeeCode, date]);
          let grouped = records.get(key);
          if (!grouped) {
            grouped = { employeeCode, date, values: {} };
            records.set(key, grouped);
          }
          grouped.values[String(record.field ?? "")] = String(record.value ?? "");
        }
        if (!data || data.length < pageSize) break;
      }
      return jsonResponse({ records: [...records.values()] });
    }
    if (action === "absentDetailsUpdate") {
      const employeeCode = requireEmployeeCode(body.employeeCode);
      const date = typeof body.date === "string" ? body.date.trim() : "";
      const year = Number(date.slice(0, 4));
      const parsedDate = new Date(`${date}T00:00:00.000Z`);
      if (
        !/^\d{4}-\d{2}-\d{2}$/.test(date) || year < 1 ||
        Number.isNaN(parsedDate.getTime()) ||
        parsedDate.toISOString().slice(0, 10) !== date
      ) {
        throw new HttpError(400, "Choose a valid absence date.");
      }
      if (
        !Array.isArray(body.changes) ||
        body.changes.length > absentSupplementalFields.size
      ) {
        throw new HttpError(400, "Choose valid Absent Monitoring fields.");
      }

      const dropdownOptions = await getDashboardDropdownOptions(
        assignmentCategory,
        spreadsheetId,
      );
      const seenFields = new Set<string>();
      const changes = body.changes.map((entry) => {
        if (!entry || typeof entry !== "object" || Array.isArray(entry)) {
          throw new HttpError(400, "Each change must contain a field and text value.");
        }
        const change = entry as { field?: unknown; value?: unknown };
        const field = normalizeHeader(change.field);
        if (!absentSupplementalFields.has(field) || seenFields.has(field)) {
          throw new HttpError(400, "Choose each Absent Monitoring field only once.");
        }
        if (typeof change.value !== "string" || change.value.length > 5000) {
          throw new HttpError(400, "Field values must be text up to 5000 characters.");
        }
        seenFields.add(field);
        if (absentTextFields.has(field)) {
          return { field, value: change.value.trim() };
        }
        const value = change.value.trim().toUpperCase();
        const allowedValues = getActiveDropdownValues(
          field,
          [...(monitoringFieldValues[field] || [])],
          dropdownOptions,
        );
        if (!allowedValues.includes(value)) {
          throw new HttpError(
            400,
            field === "typeofleave"
              ? "Choose a valid Type of Leave option."
              : "Choose Yes or No for this field.",
          );
        }
        return { field, value };
      });

      if (!changes.length) return jsonResponse({ unchanged: true });

      const sheet = await loadAbsentMonitoringSheet();
      const { headerRowNumber, header } = findAbsentMonitoringCoreHeader(
        sheet.values,
      );
      const columnIndexes: Record<string, number> = {};
      for (const field of absentSupplementalFields) {
        const aliases = new Set(
          absentEntryColumnAliases[field].map(normalizeHeader),
        );
        const matches = header.flatMap((value, index) =>
          aliases.has(normalizeHeader(value)) ? [index] : []
        );
        if (matches.length !== 1) {
          throw new HttpError(
            409,
            `The ${absentMonitoringSheetName} tab must contain a unique ${absentMonitoringHeaderLabels[field]} column.`,
          );
        }
        columnIndexes[field] = matches[0];
      }

      const codeColumn = header.findIndex((value) =>
        absentEntryColumnAliases.empcode
          .map(normalizeHeader)
          .includes(normalizeHeader(value))
      );
      const dateColumn = header.findIndex((value) =>
        absentEntryColumnAliases.date
          .map(normalizeHeader)
          .includes(normalizeHeader(value))
      );
      const matchingRowIndexes = sheet.values.flatMap((row, rowIndex) => {
        if (rowIndex < headerRowNumber) return [];
        const rowCode = String(row[codeColumn] ?? "").trim().toUpperCase();
        const serial = attendanceHeaderDateSerial(row[dateColumn]);
        const rowDate = serial === null ? null : googleDateIso(serial);
        return rowCode === employeeCode && rowDate === date ? [rowIndex] : [];
      });
      if (matchingRowIndexes.length !== 1) {
        throw new HttpError(
          matchingRowIndexes.length
            ? 409
            : 404,
          matchingRowIndexes.length
            ? "The Absent Monitoring tab has duplicate rows for this employee and date."
            : "This absent record is no longer in the live spreadsheet. Refresh and try again.",
        );
      }

      const rowIndex = matchingRowIndexes[0];
      const details = Object.fromEntries(
        [...absentSupplementalFields].map((field) => [
          field,
          String(sheet.values[rowIndex]?.[columnIndexes[field]] ?? "").trim(),
        ]),
      ) as Record<string, string>;
      changes.forEach(({ field, value }) => {
        details[field] = value;
      });
      await googleApi(
        `spreadsheets/${encodeURIComponent(sheet.spreadsheetId)}:batchUpdate`,
        {
          method: "POST",
          body: JSON.stringify({
            requests: changes.map(({ field, value }) => ({
              updateCells: {
                range: {
                  sheetId: sheet.sheetId,
                  startRowIndex: rowIndex,
                  endRowIndex: rowIndex + 1,
                  startColumnIndex: columnIndexes[field],
                  endColumnIndex: columnIndexes[field] + 1,
                },
                rows: [{
                  values: [{ userEnteredValue: { stringValue: value } }],
                }],
                fields: "userEnteredValue",
              },
            })),
          }),
        },
      );
      try {
        await saveAbsentDetailSidecar(
          spreadsheetId,
          user.id,
          [{ employeeCode, date, values: details }],
        );
      } catch (error) {
        console.error(
          "Absent details were saved to the spreadsheet but not its recovery copy:",
          error,
        );
        throw new HttpError(
          500,
          "The spreadsheet was updated, but the recovery copy could not be updated.",
        );
      }
      return jsonResponse({
        saved: true,
        values: Object.fromEntries(
          changes.map(({ field, value }) => [field, value]),
        ),
      });
    }
    const assignedSheetNames: string[] =
      Array.isArray(assignment.allowed_sheets) &&
        assignment.allowed_sheets.length
        ? assignment.allowed_sheets
        : [assignment.sheet_name];
    const isSilMasterlistAssignment =
      normalizeHeader(assignment.category) === "sil" &&
      normalizeHeader(assignment.spreadsheet_name) ===
        "greatsolomonmasterlist2026";
    const allowedSheetNames = isSilMasterlistAssignment
      ? assignedSheetNames.filter((sheetName) =>
        normalizeHeader(sheetName) !== "separated"
      )
      : assignedSheetNames;

    if (action === "manningSectionSummaryValues") {
      if (normalizeHeader(assignment.category) !== "manning") {
        throw new HttpError(
          403,
          "Manning section summary data is only available to assigned MANNING dashboards.",
        );
      }
      const metadata = await getDashboardSpreadsheet(
        manningSectionSummarySpreadsheetId,
      );
      const ranges = manningSectionSummarySheetNames.map((sheetName) => {
        const sheet = metadata.sheets?.find((item) =>
          item.properties?.title === sheetName
        )?.properties;
        const rowCount = sheet?.gridProperties?.rowCount;
        const columnCount = sheet?.gridProperties?.columnCount;
        if (
          !sheet ||
          typeof rowCount !== "number" ||
          rowCount < 1 ||
          typeof columnCount !== "number" ||
          columnCount < 1
        ) {
          throw new HttpError(
            404,
            `The configured Manning summary spreadsheet is missing the "${sheetName}" tab or its dimensions.`,
          );
        }
        const endColumnIndex = Math.min(
          columnCount - 1,
          attendanceMaxColumnIndex,
          googleSheetsMaxColumnIndex,
        );
        const escapedSheetName = sheetName.replace(/'/g, "''");
        return `'${escapedSheetName}'!A1:${
          spreadsheetColumnName(endColumnIndex)
        }${rowCount}`;
      });
      const query = new URLSearchParams({ majorDimension: "ROWS" });
      ranges.forEach((range) => query.append("ranges", range));
      const result = await googleApi(
        `spreadsheets/${
          encodeURIComponent(manningSectionSummarySpreadsheetId)
        }/values:batchGet?${query}`,
      );
      const valueRanges = Array.isArray(result.valueRanges)
        ? result.valueRanges as Array<{ values?: unknown[][] }>
        : [];
      return jsonResponse({
        sheets: Object.fromEntries(
          manningSectionSummarySheetNames.map((sheetName, index) => [
            sheetName,
            { values: valueRanges[index]?.values || [] },
          ]),
        ),
      });
    }

    if (action === "mfrValuesBatch") {
      if (
        !Array.isArray(body.sheetNames) ||
        body.sheetNames.length < 1 ||
        body.sheetNames.length > 8
      ) {
        throw new HttpError(
          400,
          "Request between 1 and 8 assigned Plantilla or Tardiness tabs at a time.",
        );
      }
      const sheetNames = body.sheetNames.map((value) => {
        if (typeof value !== "string" || !allowedSheetNames.includes(value)) {
          throw new HttpError(
            403,
            "A requested tab is not included in your dashboard assignment.",
          );
        }
        return value;
      });
      if (new Set(sheetNames).size !== sheetNames.length) {
        throw new HttpError(400, "Dashboard tab names must be unique.");
      }

      const metadata = await getDashboardSpreadsheet(spreadsheetId);
      const sheetNamesWithRanges: string[] = [];
      const ranges: string[] = [];
      const errors: Record<string, string> = {};
      sheetNames.forEach((name) => {
        const sheet = metadata.sheets?.find((item) =>
          item.properties?.title === name
        )?.properties;
        if (!sheet || typeof sheet.sheetId !== "number") {
          errors[name] = "That sheet tab is not part of your assigned spreadsheet.";
          return;
        }
        const rowCount = sheet.gridProperties?.rowCount;
        const lastRow = typeof rowCount === "number" && rowCount > 0
          ? rowCount
          : 10_000;
        sheetNamesWithRanges.push(name);
        const escapedSheetName = name.replace(/'/g, "''");
        ranges.push(`'${escapedSheetName}'!A1:Z${lastRow}`);
      });
      let valueRanges: Array<{ values?: unknown[][] }> = [];
      if (ranges.length) {
        const query = new URLSearchParams({ majorDimension: "ROWS" });
        ranges.forEach((range) => query.append("ranges", range));
        const result = await googleApi(
          `spreadsheets/${encodeURIComponent(spreadsheetId)}/values:batchGet?${query}`,
        );
        valueRanges = Array.isArray(result.valueRanges)
          ? result.valueRanges as Array<{ values?: unknown[][] }>
          : [];
      }
      const sheets: Record<string, { values: unknown[][] }> = {};
      sheetNamesWithRanges.forEach((name, index) => {
        sheets[name] = { values: valueRanges[index]?.values || [] };
      });
      return jsonResponse({
        sheets,
        errors,
      });
    }

    if (action === "attendanceValuesBatch") {
      if (
        !Array.isArray(body.sheetNames) ||
        body.sheetNames.length < 1 ||
        body.sheetNames.length > 8
      ) {
        throw new HttpError(
          400,
          "Request between 1 and 8 assigned Attendance tabs at a time.",
        );
      }
      const sheetNames = body.sheetNames.map((value) => {
        if (typeof value !== "string" || !allowedSheetNames.includes(value)) {
          throw new HttpError(
            403,
            "A requested tab is not included in your Attendance assignment.",
          );
        }
        return value;
      });
      if (new Set(sheetNames).size !== sheetNames.length) {
        throw new HttpError(400, "Attendance tab names must be unique.");
      }

      const metadata = await getDashboardSpreadsheet(spreadsheetId);
      const sheetProperties = sheetNames.map((sheetName) =>
        findSheet(metadata, sheetName)
      );
      const headerRanges = sheetNames.map((sheetName, index) => {
        const columnCount = sheetProperties[index].gridProperties?.columnCount;
        const scanEndColumnIndex = typeof columnCount === "number"
          ? Math.min(columnCount - 1, googleSheetsMaxColumnIndex)
          : googleSheetsMaxColumnIndex;
        const escapedSheetName = sheetName.replace(/'/g, "''");
        return `'${escapedSheetName}'!A1:${
          spreadsheetColumnName(scanEndColumnIndex)
        }50`;
      });
      const makeBatchQuery = (
        rangesToRead: string[],
      ) => {
        const query = new URLSearchParams({ majorDimension: "ROWS" });
        rangesToRead.forEach((range) => query.append("ranges", range));
        return query.toString();
      };
      const headerResult = await googleApi(
        `spreadsheets/${encodeURIComponent(spreadsheetId)}/values:batchGet?${
          makeBatchQuery(headerRanges)
        }`,
      );
      const headerRangesResult = Array.isArray(headerResult.valueRanges)
        ? headerResult.valueRanges as Array<{ values?: unknown[][] }>
        : [];
      const ranges = sheetNames.map((sheetName, index) => {
        const sheet = sheetProperties[index];
        const rowCount = sheet.gridProperties?.rowCount;
        const columnCount = sheet.gridProperties?.columnCount;
        if (
          typeof rowCount !== "number" || rowCount < 1 ||
          typeof columnCount !== "number" || columnCount < 1
        ) {
          throw new HttpError(
            500,
            `Could not determine the size of the "${sheetName}" Attendance tab.`,
          );
        }
        let lastUsedColumnIndex = attendanceMaxColumnIndex;
        (headerRangesResult[index]?.values || []).forEach((row) => {
          if (!Array.isArray(row)) return;
          row.forEach((cell, cellIndex) => {
            if (hasCellData(cell)) {
              lastUsedColumnIndex = Math.max(lastUsedColumnIndex, cellIndex);
            }
          });
        });
        const endColumnIndex = Math.min(
          Math.max(lastUsedColumnIndex, Math.min(columnCount - 1, attendanceMaxColumnIndex)),
          googleSheetsMaxColumnIndex,
        );
        const escapedSheetName = sheetName.replace(/'/g, "''");
        return `'${escapedSheetName}'!A1:${
          spreadsheetColumnName(endColumnIndex)
        }${rowCount}`;
      });
      const formattedResult = await googleApi(
        `spreadsheets/${encodeURIComponent(spreadsheetId)}/values:batchGet?${
          makeBatchQuery(ranges)
        }`,
      );
      const formattedRanges = Array.isArray(formattedResult.valueRanges)
        ? formattedResult.valueRanges as Array<{ values?: unknown[][] }>
        : [];
      return jsonResponse({
        sheets: Object.fromEntries(sheetNames.map((sheetName, index) => [
          sheetName,
          {
            values: formattedRanges[index]?.values || [],
          },
        ])),
      });
    }

    if (action === "options") {
      if (
        normalizeHeader(assignment.category) !== "manning" ||
        !allowedSheetNames.some(isWritableSheetName)
      ) {
        throw new HttpError(
          403,
          "Dropdown options are only available for MANNING assignments.",
        );
      }
      return jsonResponse(
        await getDropdownOptions(
          assignment.spreadsheet_name || assignment.spreadsheet_id,
        ),
      );
    }

    if (action === "metadata") {
      return jsonResponse({
        category: assignment.category,
        defaultSheetName: assignment.sheet_name,
        sheets: [...new Set(
          allowedSheetNames.filter((sheetName) =>
            typeof sheetName === "string" && sheetName.trim()
          ),
        )].map((title) => ({ properties: { title } })),
      });
    }

    const sheetName = typeof body.sheetName === "string"
      ? body.sheetName.trim()
      : "";
    if (
      action !== "qualifyManualData" &&
      action !== "qualifyRecords" &&
      !sheetName
    ) {
      throw new HttpError(400, "Choose a sheet tab.");
    }
    if (
      sheetName &&
      action !== "qualifyManualData" &&
      action !== "qualifyRecords" &&
      !allowedSheetNames.includes(sheetName)
    ) {
      throw new HttpError(
        403,
        "That tab is not included in your dashboard assignment.",
      );
    }
    if (
      [
        "leaveEmployeeLookup",
        "leaveRowAppend",
        "leaveRowUpdate",
        "leaveRowDelete",
      ].includes(action) &&
      normalizeHeader(sheetName) !== "leavemonitoring"
    ) {
      throw new HttpError(
        403,
        "Leave entries can only be accessed in the LEAVE MONITORING tab.",
      );
    }
    if (
      [
        "masterlistFields",
        "masterlistRegularize",
        "masterlistRowAppend",
        "masterlistRowUpdate",
        "masterlistInactiveRowUpdate",
        "mikaDataReplace",
      ].includes(action) &&
      normalizeHeader(sheetName) !== "masterlisttemplate"
    ) {
      throw new HttpError(
        403,
        "Masterlist entries can only be added to the MASTERLIST TEMPLATE sheet.",
      );
    }
    if (
      ["append", "update", "delete"].includes(action) &&
      (
        normalizeHeader(assignment.category) !== "manning" ||
        !isWritableSheetName(sheetName)
      )
    ) {
      throw new HttpError(
        403,
        "Editing and deletion are only allowed in the MANNING dashboard on the MANNING tab.",
      );
    }
    const isPlantillaCrossTrainingSheet =
      normalizeHeader(assignment.category) === "manning" &&
      attendanceRowEditSpreadsheetNames.has(
        normalizeHeader(assignment.spreadsheet_name),
      ) &&
      normalizeHeader(sheetName) === "attendancecrosstraining";
    if (
      [
        "plantillaRowAppend",
        "plantillaRowUpdate",
        "plantillaRowDelete",
      ].includes(action) &&
      !isPlantillaCrossTrainingSheet
    ) {
      throw new HttpError(
        403,
        "Row editing is only available on an assigned ATTENDANCE CROSS TRAINING tab.",
      );
    }
    const isPlantillaAttendanceRelieverSheet =
      normalizeHeader(assignment.category) === "manning" &&
      attendanceRowEditSpreadsheetNames.has(
        normalizeHeader(assignment.spreadsheet_name),
      ) &&
      normalizeHeader(sheetName) === "attendancereliever";
    if (
      [
        "attendanceRelieverRowAppend",
        "attendanceRelieverRowUpdate",
        "attendanceRelieverRowDelete",
      ].includes(action) &&
      !isPlantillaAttendanceRelieverSheet
    ) {
      throw new HttpError(
        403,
        "Row editing is only available on an assigned ATTENDANCE RELIEVER tab.",
      );
    }
    if (action === "qualifyManualData") {
      const mode = String(body.mode || "read").trim().toLowerCase();
      const metadata = await getDashboardSpreadsheet(qualifySpreadsheetId);
      const idrSheet = (metadata.sheets || []).find((item) =>
        normalizeHeader(item.properties?.title) === "idr"
      );
      const mikaSheet = (metadata.sheets || []).find((item) =>
        ["mika", "mikasheet"].includes(
          normalizeHeader(item.properties?.title),
        )
      );
      if (!idrSheet?.properties?.title) {
        throw new HttpError(404, 'The "IDR" tab could not be found.');
      }
      if (!mikaSheet?.properties?.title) {
        throw new HttpError(404, 'The "MIKA" tab could not be found.');
      }

      let manualSheet = (metadata.sheets || []).find((item) =>
        normalizeHeader(item.properties?.title) === "idrmanual"
      );
      if (!manualSheet && mode !== "lookup") {
        await googleApi(
          `spreadsheets/${encodeURIComponent(qualifySpreadsheetId)}:batchUpdate`,
          {
            method: "POST",
            body: JSON.stringify({
              requests: [{
                addSheet: {
                  properties: {
                    title: "IDR MANUAL",
                    gridProperties: {
                      rowCount: 1000,
                      columnCount: 9,
                    },
                  },
                },
              }],
            }),
          },
        );
        const refreshedMetadata = await getDashboardSpreadsheet(
          qualifySpreadsheetId,
        );
        manualSheet = (refreshedMetadata.sheets || []).find((item) =>
          normalizeHeader(item.properties?.title) === "idrmanual"
        );
        if (manualSheet?.properties?.title) {
          await googleApi(
            `spreadsheets/${encodeURIComponent(qualifySpreadsheetId)}/values/${
              sheetRange("IDR MANUAL", "A2:I2")
            }?valueInputOption=USER_ENTERED`,
            {
              method: "PUT",
              body: JSON.stringify({
                values: [[
                  "EMPCODE",
                  "FULLNAME",
                  "MIKA STATUS",
                  "VIOLATION",
                  "DATE OF INCIDENT",
                  "NO OF OFFENSE",
                  "LEFT DAYS",
                  "AVAILMENT DATE",
                  "ELIGIBILITY",
                ]],
              }),
            },
          );
        }
      }
      if (!manualSheet?.properties?.title && mode !== "lookup") {
        throw new HttpError(500, 'Could not create the "IDR MANUAL" tab.');
      }

      const mikaValues = await googleApi(
        `spreadsheets/${encodeURIComponent(qualifySpreadsheetId)}/values/${
          sheetRange(mikaSheet.properties.title, "A1:F10000")
        }`,
      );
      const mikaRows = Array.isArray(mikaValues.values)
        ? mikaValues.values as unknown[][]
        : [];
      const mikaDataRows = mikaRows.slice(2);
      if (mode === "lookup") {
        const empCode = requireEmployeeCode(body.empCode);
        const match = mikaDataRows.find((row) =>
          String(row[0] ?? "").trim().toUpperCase() === empCode
        );
        return jsonResponse({
          found: Boolean(match),
          fullname: match ? String(match[1] ?? "").trim() : "",
          mikaStatus: match
            ? String(match[4] ?? "").trim().toUpperCase()
            : "",
        });
      }

      const manualValues = await googleApi(
        `spreadsheets/${encodeURIComponent(qualifySpreadsheetId)}/values/${
          sheetRange(manualSheet!.properties!.title, "A1:I10000")
        }`,
      );
      const manualRows = Array.isArray(manualValues.values)
        ? manualValues.values as unknown[][]
        : [];
      if (mode === "read") {
        return jsonResponse({
          values: manualRows,
        });
      }
      if (mode === "delete") {
        const rowNumber = Number(body.rowNumber);
        const empCode = String(body.empCode || "").trim().toUpperCase();
        const violation = String(body.violation || "").trim().toUpperCase();
        if (!Number.isInteger(rowNumber) || rowNumber < 3) {
          throw new HttpError(400, "Choose a valid manual entry.");
        }
        const sheetProperties = manualSheet!.properties!;
        const sheetId = sheetProperties.sheetId;
        if (typeof sheetId !== "number") {
          throw new HttpError(500, "Could not determine the IDR MANUAL tab.");
        }
        if (empCode && violation) {
          const matchingRowIndex = manualRows.findIndex((row, index) =>
            index >= 2 &&
            String(row[0] ?? "").trim().toUpperCase() === empCode &&
            String(row[3] ?? "").trim().toUpperCase() === violation
          );
          if (matchingRowIndex >= 2) {
            await googleApi(
              `spreadsheets/${encodeURIComponent(qualifySpreadsheetId)}/values/${
                sheetRange(manualSheet!.properties!.title!, `A${matchingRowIndex + 1}:I${matchingRowIndex + 1}`)
              }:clear`,
              { method: "POST" },
            );
            return jsonResponse({ deleted: true });
          }
        }
        await googleApi(
          `spreadsheets/${encodeURIComponent(qualifySpreadsheetId)}/values/${
            sheetRange(manualSheet!.properties!.title!, `A${rowNumber}:I${rowNumber}`)
          }:clear`,
          { method: "POST" },
        );
        return jsonResponse({ deleted: true });
      }
      if (mode !== "append") {
        throw new HttpError(400, "Unsupported manual qualification mode.");
      }

      const empCode = requireEmployeeCode(body.empCode);
      const violation = String(body.violation || "").trim();
      const incidentDateValue = String(body.incidentDate || "").trim();
      if (!violation) throw new HttpError(400, "Choose a violation.");
      if (!incidentDateValue) {
        throw new HttpError(400, "Choose an incident date.");
      }
      const incidentSerial = masterlistDateSerial(incidentDateValue);
      if (!incidentSerial) {
        throw new HttpError(400, "Enter a valid incident date.");
      }
      const mikaMatch = mikaDataRows.find((row) =>
        String(row[0] ?? "").trim().toUpperCase() === empCode
      );
      const fullname = mikaMatch ? String(mikaMatch[1] ?? "").trim() : "";
      const mikaStatus = mikaMatch ? String(mikaMatch[4] ?? "").trim() : "";

      const idrValues = await googleApi(
        `spreadsheets/${encodeURIComponent(qualifySpreadsheetId)}/values/${
          sheetRange(idrSheet.properties.title, "A1:R10000")
        }`,
      );
      const idrRows = Array.isArray(idrValues.values)
        ? idrValues.values as unknown[][]
        : [];
      let offenseNumber = 0;
      idrRows.slice(9).forEach((row) => {
        if (
          String(row[1] ?? "").trim().toUpperCase() === empCode &&
          String(row[10] ?? "").trim().toUpperCase() === violation.toUpperCase() &&
          /PENDIN|ON GOING/i.test(String(row[17] ?? "").trim())
        ) {
          offenseNumber += 1;
        }
      });
      manualRows.slice(2).forEach((row) => {
        if (
          String(row[0] ?? "").trim().toUpperCase() === empCode &&
          String(row[3] ?? "").trim().toUpperCase() === violation.toUpperCase()
        ) {
          offenseNumber += 1;
        }
      });
      offenseNumber += 1;

      const periodDays = offenseNumber === 1
        ? 60
        : offenseNumber === 2
        ? 120
        : 180;
      const availmentSerial = incidentSerial + periodDays;
      const todaySerial = masterlistDateSerial(
        new Date().toISOString().slice(0, 10),
      );
      const leftDays = availmentSerial - todaySerial < 0
        ? "EXPIRED"
        : String(availmentSerial - todaySerial);
      const eligibility = todaySerial >= availmentSerial
        ? "ELIGIBLE"
        : "NOT ELIGIBLE";

      const manualSheetName = manualSheet!.properties!.title!;
      const rowValues = [[
        empCode,
        fullname,
        mikaStatus,
        violation,
        incidentSerial,
        offenseNumber,
        leftDays,
        availmentSerial,
        eligibility,
      ]];
      let nextRowNumber = 3;
      for (let index = 2; index < manualRows.length; index += 1) {
        if (!manualRows[index]?.some(hasCellData)) {
          nextRowNumber = index + 1;
          break;
        }
        nextRowNumber = index + 2;
      }
      const nextRowRange = sheetRange(
        manualSheetName,
        `A${nextRowNumber}:I${nextRowNumber}`,
      );
      const valueQuery = new URLSearchParams({
        valueInputOption: "USER_ENTERED",
      });
      await googleApi(
        `spreadsheets/${encodeURIComponent(qualifySpreadsheetId)}/values/${nextRowRange}?${valueQuery}`,
        {
          method: "PUT",
          body: JSON.stringify({
            majorDimension: "ROWS",
            values: rowValues,
          }),
        },
      );
      return jsonResponse({
        saved: true,
      });
    }

    if (action === "qualifyRecords") {
      if (
        normalizeHeader(sheetName) !== "idr" &&
        !normalizeHeader(sheetName).includes("idr")
      ) {
        throw new HttpError(
          403,
          "Qualification records are only available from an assigned IDR tab.",
        );
      }
      const idrPath = sheetRange(
        sheetName,
        "A1:Z10000",
      );
      const idrValuesResult = await googleApi(
        `spreadsheets/${encodeURIComponent(qualifySpreadsheetId)}/values/${idrPath}`,
      );
      const mikaMetadata = await getDashboardSpreadsheet(qualifySpreadsheetId);
      const mikaSheet = (mikaMetadata.sheets || []).find((item) =>
        ["mika", "mikasheet"].includes(
          normalizeHeader(item.properties?.title),
        )
      );
      const mikaSheetName = mikaSheet?.properties?.title;
      if (!mikaSheetName) {
        throw new HttpError(404, 'The "MIKA" tab could not be found.');
      }
      const mikaPath = sheetRange(mikaSheetName, "A1:F10000");
      const mikaValuesResult = await googleApi(
        `spreadsheets/${encodeURIComponent(qualifySpreadsheetId)}/values/${mikaPath}`,
      );
      return jsonResponse({
        idrValues: Array.isArray(idrValuesResult.values)
          ? idrValuesResult.values
          : [],
        idrRawValues: Array.isArray(idrValuesResult.values)
          ? idrValuesResult.values
          : [],
        mikaValues: Array.isArray(mikaValuesResult.values)
          ? mikaValuesResult.values
          : [],
        mikaRawValues: Array.isArray(mikaValuesResult.values)
          ? mikaValuesResult.values
          : [],
      });
    }

    if (action === "mikaDataReplace") {
      const uploadRows = validateMikaUploadRows(body.rows);
      const targetMetadata = await getDashboardSpreadsheet(
        mikaUploadSpreadsheetId,
      );
      const mikaSheets = (targetMetadata.sheets || []).filter((item) =>
        ["mika", "mikasheet"].includes(
          normalizeHeader(item.properties?.title),
        )
      );
      if (mikaSheets.length !== 1) {
        throw new HttpError(
          404,
          'Could not uniquely find the "MIKA" tab in the upload spreadsheet.',
        );
      }
      const mikaSheet = mikaSheets[0].properties;
      const mikaSheetId = mikaSheet?.sheetId;
      const gridRowCount = mikaSheet?.gridProperties?.rowCount;
      const mikaSheetName = mikaSheet?.title;
      if (
        typeof mikaSheetId !== "number" ||
        typeof gridRowCount !== "number" ||
        !mikaSheetName
      ) {
        throw new HttpError(500, "Could not read the MIKA sheet details.");
      }

      const oldValuesResult = await googleApi(
        `spreadsheets/${encodeURIComponent(mikaUploadSpreadsheetId)}/values/${
          sheetRange(mikaSheetName, "A3:F")
        }`,
      );
      const oldValues = Array.isArray(oldValuesResult.values)
        ? oldValuesResult.values as unknown[][]
        : [];
      const rowsToReplace = Math.max(oldValues.length, uploadRows.length);
      const requiredRowCount = uploadRows.length + 2;
      const requests: Record<string, unknown>[] = [];
      if (requiredRowCount > gridRowCount) {
        requests.push({
          appendDimension: {
            sheetId: mikaSheetId,
            dimension: "ROWS",
            length: requiredRowCount - gridRowCount,
          },
        });
      }
      requests.push({
        repeatCell: {
          range: {
            sheetId: mikaSheetId,
            startRowIndex: 2,
            endRowIndex: 2 + rowsToReplace,
            startColumnIndex: 0,
            endColumnIndex: 6,
          },
          cell: {},
          fields: "userEnteredValue",
        },
      });
      requests.push({
        updateCells: {
          start: {
            sheetId: mikaSheetId,
            rowIndex: 2,
            columnIndex: 0,
          },
          rows: uploadRows.map((row) => ({
            values: row.map((value) =>
              value ? { userEnteredValue: { stringValue: value } } : {}
            ),
          })),
          fields: "userEnteredValue",
        },
      });
      await googleApi(
        `spreadsheets/${encodeURIComponent(mikaUploadSpreadsheetId)}:batchUpdate`,
        {
          method: "POST",
          body: JSON.stringify({ requests }),
        },
      );
      return jsonResponse({
        updatedRows: uploadRows.length,
        range: "MIKA!A3:F",
      });
    }

    const metadata = action === "attendanceCellUpdate"
      ? await getAttendanceUpdateSpreadsheet(spreadsheetId)
      : await getDashboardSpreadsheet(spreadsheetId);
    const sheet = findSheet(metadata, sheetName);

    if (action === "attendanceArchiveCreate") {
      const lockToken = crypto.randomUUID();
      const { data: lockAcquired, error: lockError } = await adminClient.rpc(
        "try_acquire_tardiness_backup_lock",
        {
          p_source_spreadsheet_id: spreadsheetId,
          p_source_sheet_name: sheetName,
          p_lock_token: lockToken,
          p_lease_seconds: 900,
        },
      );
      if (lockError) {
        console.error("Could not acquire Attendance archive lock:", lockError);
        throw new HttpError(
          503,
          "Could not confirm whether another Attendance backup is running. Please try again.",
        );
      }
      if (lockAcquired !== true) {
        throw new HttpError(
          409,
          "Another backup is already running for this Attendance sheet. Wait for it to finish before starting another.",
        );
      }

      let archiveError: unknown;
      try {
        return jsonResponse(await createAttendanceArchive(
          spreadsheetId,
          sheetName,
          sheet,
          assignment.spreadsheet_name || "",
        ));
      } catch (error) {
        archiveError = error;
        throw error;
      } finally {
        let lockReleased = false;
        let releaseError: unknown;
        try {
          const result = await adminClient.rpc(
            "release_tardiness_backup_lock",
            {
              p_source_spreadsheet_id: spreadsheetId,
              p_source_sheet_name: sheetName,
              p_lock_token: lockToken,
            },
          );
          lockReleased = result.data === true;
          releaseError = result.error;
        } catch (error) {
          releaseError = error;
        }
        if (releaseError || !lockReleased) {
          console.error(
            "Could not release Attendance archive lock:",
            releaseError || "The lock token was not found.",
          );
          if (!archiveError) {
            throw new HttpError(
              500,
              "The Attendance archive was created, but its lock could not be released. It will expire automatically; verify the archive before retrying.",
            );
          }
        }
      }
    }

    if (action === "absentArchiveCreate") {
      const lockToken = crypto.randomUUID();
      const { data: lockAcquired, error: lockError } = await adminClient.rpc(
        "try_acquire_tardiness_backup_lock",
        {
          p_source_spreadsheet_id: spreadsheetId,
          p_source_sheet_name: sheetName,
          p_lock_token: lockToken,
          p_lease_seconds: 900,
        },
      );
      if (lockError) {
        console.error("Could not acquire absent archive lock:", lockError);
        throw new HttpError(
          503,
          "Could not confirm whether another archive is running. Please try again.",
        );
      }
      if (lockAcquired !== true) {
        throw new HttpError(
          409,
          "Another archive is already running for this dashboard. Wait for it to finish before starting another.",
        );
      }

      let archiveError: unknown;
      try {
        return jsonResponse(await createAbsentAttendanceArchive(
          spreadsheetId,
          sheetName,
          user.id,
          body.rows,
        ));
      } catch (error) {
        archiveError = error;
        throw error;
      } finally {
        let lockReleased = false;
        let releaseError: unknown;
        try {
          const result = await adminClient.rpc(
            "release_tardiness_backup_lock",
            {
              p_source_spreadsheet_id: spreadsheetId,
              p_source_sheet_name: sheetName,
              p_lock_token: lockToken,
            },
          );
          lockReleased = result.data === true;
          releaseError = result.error;
        } catch (error) {
          releaseError = error;
        }
        if (releaseError || !lockReleased) {
          console.error(
            "Could not release absent archive lock:",
            releaseError || "The lock token was not found.",
          );
          if (!archiveError) {
            throw new HttpError(
              500,
              "The absent archive was created, but its lock could not be released. It will expire automatically; verify the archive before retrying.",
            );
          }
        }
      }
    }

    if (action === "tardinessArchiveCreate") {
      const lockToken = crypto.randomUUID();
      const { data: lockAcquired, error: lockError } = await adminClient.rpc(
        "try_acquire_tardiness_backup_lock",
        {
          p_source_spreadsheet_id: spreadsheetId,
          p_source_sheet_name: sheetName,
          p_lock_token: lockToken,
          p_lease_seconds: 900,
        },
      );
      if (lockError) {
        console.error("Could not acquire monitoring backup lock:", lockError);
        throw new HttpError(
          503,
          "Could not confirm whether another backup is running. Please try again.",
        );
      }
      if (lockAcquired !== true) {
        throw new HttpError(
          409,
          "Another monitoring backup is already running for this sheet. Wait for it to finish before starting another.",
        );
      }

      let backupError: unknown;
      try {
        return jsonResponse(await createTardinessArchive(
          spreadsheetId,
          sheetName,
          sheet,
          user.id,
          normalizeHeader(assignment.category) === "dashboard3",
        ));
      } catch (error) {
        backupError = error;
        throw error;
      } finally {
        let lockReleased = false;
        let releaseError: unknown;
        try {
          const result = await adminClient.rpc(
            "release_tardiness_backup_lock",
            {
              p_source_spreadsheet_id: spreadsheetId,
              p_source_sheet_name: sheetName,
              p_lock_token: lockToken,
            },
          );
          lockReleased = result.data === true;
          releaseError = result.error;
        } catch (error) {
          releaseError = error;
        }
        if (releaseError || !lockReleased) {
          console.error(
            "Could not release monitoring backup lock:",
            releaseError || "The lock token was not found.",
          );
          if (!backupError) {
            throw new HttpError(
              500,
              "The backup request finished, but its lock could not be released. It will expire automatically; verify the backup before retrying.",
            );
          }
        }
      }
    }

    if (action === "tardinessArchiveList") {
      const { data: archives, error } = await adminClient
        .from("tardiness_archives")
        .select(
          "id, archive_spreadsheet_id, archive_name, archive_url, archived_at, record_count",
        )
        .eq("source_spreadsheet_id", spreadsheetId)
        .eq("source_sheet_name", sheetName)
        .order("archived_at", { ascending: false });
      if (error) {
        throw new HttpError(500, "Could not load monitoring archives.");
      }
      const availableArchives: typeof archives = [];
      const deletedArchiveIds: string[] = [];
      const archivePrefix = normalizeHeader(assignment.category) === "dashboard3"
        ? "# ABSENT MONITORING ARCHIVED"
        : "# TARDINESS MONITORING ARCHIVED";
      for (const archive of (archives || []).filter((item) =>
        item.archive_name.startsWith(archivePrefix)
      )) {
        try {
          const driveFile = await googleDriveApi(
            `files/${encodeURIComponent(archive.archive_spreadsheet_id)}?fields=id,trashed&supportsAllDrives=true`,
          ) as { id?: string; trashed?: boolean };
          if (driveFile.trashed) {
            deletedArchiveIds.push(archive.id);
          } else {
            availableArchives.push(archive);
          }
        } catch (archiveError) {
          if (
            archiveError instanceof HttpError &&
            archiveError.status === 404
          ) {
            deletedArchiveIds.push(archive.id);
            continue;
          }
          throw archiveError;
        }
      }
      if (deletedArchiveIds.length) {
        const { error: cleanupError } = await adminClient
          .from("tardiness_archives")
          .delete()
          .in("id", deletedArchiveIds);
        if (cleanupError) {
          throw new HttpError(
            500,
            "Could not remove deleted backup entries from the archive list.",
          );
        }
      }
      return jsonResponse({ archives: availableArchives });
    }

    if (action === "tardinessArchiveValues") {
      const archiveId = typeof body.archiveId === "string"
        ? body.archiveId.trim()
        : "";
      if (!archiveId) {
        throw new HttpError(400, "Choose a monitoring archive.");
      }
      const { data: archive, error } = await adminClient
        .from("tardiness_archives")
        .select("archive_spreadsheet_id, archive_sheet_name, archive_name")
        .eq("id", archiveId)
        .eq("source_spreadsheet_id", spreadsheetId)
        .eq("source_sheet_name", sheetName)
        .maybeSingle();
      if (error) {
        throw new HttpError(500, "Could not verify the selected archive.");
      }
      const archivePrefix = normalizeHeader(assignment.category) === "dashboard3"
        ? "# ABSENT MONITORING ARCHIVED"
        : "# TARDINESS MONITORING ARCHIVED";
      if (!archive || !archive.archive_name.startsWith(archivePrefix)) {
        throw new HttpError(
          404,
          "That archive is not available for the selected monitoring table.",
        );
      }
      const archiveMetadata = await googleApi(
        spreadsheetMetadataPath(archive.archive_spreadsheet_id),
      ) as SheetMetadata;
      const archiveSheetNames = (archiveMetadata.sheets || [])
        .map((item) => item.properties?.title)
        .filter((title): title is string => Boolean(title));
      const archiveSheetName = archiveSheetNames.includes(
          archive.archive_sheet_name,
        )
        ? archive.archive_sheet_name
        : archiveSheetNames.includes(archive.archive_name)
        ? archive.archive_name
        : "";
      if (!archiveSheetName) {
        throw new HttpError(
          404,
          "The selected backup no longer contains its archived table.",
        );
      }
      const archiveValues = await googleApi(
        `spreadsheets/${
          encodeURIComponent(archive.archive_spreadsheet_id)
        }/values/${sheetRange(archiveSheetName, "A1:ZZ10000")}`,
      );
      return jsonResponse({
        values: Array.isArray(archiveValues.values)
          ? archiveValues.values
          : [],
      });
    }

    if (action === "attendanceArchiveList") {
      const {
        folderId: archiveFolderId,
        accessToken: googleDriveAccessToken,
      } = await getMonitoringArchiveDestination("ATTENDANCE MONITORING ARCHIVE");
      const archiveQuery = new URLSearchParams({
        q: `'${archiveFolderId}' in parents and mimeType = 'application/vnd.google-apps.spreadsheet' and trashed = false`,
        fields: "files(id,name,webViewLink,createdTime,parents,mimeType,appProperties)",
        orderBy: "createdTime desc",
        pageSize: "1000",
        supportsAllDrives: "true",
        includeItemsFromAllDrives: "true",
      });
      const archiveResult = await googleDriveApi(
        `files?${archiveQuery}`,
        {},
        googleDriveAccessToken,
      ) as {
        files?: Array<{
          id?: string;
          name?: string;
          webViewLink?: string;
          createdTime?: string;
          parents?: string[];
          mimeType?: string;
          appProperties?: Record<string, string>;
        }>;
      };
      const archives = (archiveResult.files || [])
        .filter((file) =>
          typeof file.id === "string" &&
          typeof file.name === "string" &&
          file.name.startsWith("# ATTENDANCE MONITORING ARCHIVED -") &&
          file.mimeType === "application/vnd.google-apps.spreadsheet" &&
          file.parents?.includes(archiveFolderId) &&
          file.appProperties?.sourceSpreadsheetId === spreadsheetId &&
          file.appProperties?.sourceSheetName === sheetName
        )
        .map((file) => ({
          id: file.id!,
          archive_name: file.name!,
          archive_url: file.webViewLink ||
            `https://docs.google.com/spreadsheets/d/${file.id}/edit`,
          archived_at: file.createdTime || null,
        }));
      return jsonResponse({ archives });
    }

    if (action === "attendanceArchiveValues") {
      const archiveId = typeof body.archiveId === "string"
        ? body.archiveId.trim()
        : "";
      if (!archiveId) {
        throw new HttpError(400, "Choose an Attendance archive.");
      }
      const {
        folderId: archiveFolderId,
        accessToken: googleDriveAccessToken,
      } = await getMonitoringArchiveDestination("ATTENDANCE MONITORING ARCHIVE");
      const archiveFile = await googleDriveApi(
        `files/${encodeURIComponent(archiveId)}?fields=id,name,mimeType,parents,trashed,appProperties&supportsAllDrives=true`,
        {},
        googleDriveAccessToken,
      ) as {
        id?: string;
        name?: string;
        mimeType?: string;
        parents?: string[];
        trashed?: boolean;
        appProperties?: Record<string, string>;
      };
      if (
        archiveFile.trashed ||
        archiveFile.mimeType !== "application/vnd.google-apps.spreadsheet" ||
        !archiveFile.parents?.includes(archiveFolderId) ||
        !archiveFile.name?.startsWith("# ATTENDANCE MONITORING ARCHIVED -") ||
        archiveFile.appProperties?.sourceSpreadsheetId !== spreadsheetId ||
        archiveFile.appProperties?.sourceSheetName !== sheetName
      ) {
        throw new HttpError(
          404,
          "That file is not an archive for the selected Attendance sheet.",
        );
      }
      const archiveMetadata = await googleApi(
        spreadsheetMetadataPath(archiveId),
      ) as SheetMetadata;
      const archiveSheet = (archiveMetadata.sheets || []).find((item) =>
        item.properties?.title === archiveFile.name
      );
      const archiveSheetProperties = archiveSheet?.properties;
      const archiveSheetName = archiveSheetProperties?.title;
      if (!archiveSheetName) {
        throw new HttpError(
          404,
          "The selected archive no longer contains its Attendance sheet.",
        );
      }
      const rowCount = archiveSheetProperties?.gridProperties?.rowCount;
      const columnCount = archiveSheetProperties?.gridProperties?.columnCount;
      if (
        typeof rowCount !== "number" || rowCount < 1 ||
        typeof columnCount !== "number" || columnCount < 1
      ) {
        throw new HttpError(
          500,
          "Could not determine the size of the archived Attendance sheet.",
        );
      }
      const scanEndColumnIndex = Math.min(
        columnCount - 1,
        googleSheetsMaxColumnIndex,
      );
      const archiveHeaderRange = sheetRange(
        archiveSheetName,
        `A1:${spreadsheetColumnName(scanEndColumnIndex)}50`,
      );
      const archiveHeaderResult = await googleApi(
        `spreadsheets/${encodeURIComponent(archiveId)}/values/${archiveHeaderRange}`,
      );
      const archiveHeaderValues = Array.isArray(archiveHeaderResult.values)
        ? archiveHeaderResult.values as unknown[][]
        : [];
      let lastUsedColumnIndex = attendanceMaxColumnIndex;
      archiveHeaderValues.forEach((row) => {
        if (!Array.isArray(row)) return;
        row.forEach((value, index) => {
          if (hasCellData(value)) {
            lastUsedColumnIndex = Math.max(lastUsedColumnIndex, index);
          }
        });
      });
      const endColumnIndex = Math.min(
        Math.max(
          lastUsedColumnIndex,
          Math.min(columnCount - 1, attendanceMaxColumnIndex),
        ),
        googleSheetsMaxColumnIndex,
      );
      const archiveValuesRange = sheetRange(
        archiveSheetName,
        `A1:${spreadsheetColumnName(endColumnIndex)}${rowCount}`,
      );
      const archiveValuesPath =
        `spreadsheets/${encodeURIComponent(archiveId)}/values/${
          archiveValuesRange
        }`;
      const rawValueQuery = new URLSearchParams({
        valueRenderOption: "UNFORMATTED_VALUE",
      });
      const [archiveValues, archiveRawValues] = await Promise.all([
        googleApi(archiveValuesPath),
        googleApi(`${archiveValuesPath}?${rawValueQuery}`),
      ]);
      return jsonResponse({
        values: Array.isArray(archiveValues.values)
          ? archiveValues.values
          : [],
        rawValues: Array.isArray(archiveRawValues.values)
          ? archiveRawValues.values
          : [],
      });
    }

    if (action === "leaveEmployeeLookup") {
      const empCode = requireEmployeeCode(body.empCode);
      return jsonResponse(await findLeaveMonitoringEmployee(empCode));
    }

    if (
      [
        "leaveRowAppend",
        "leaveRowUpdate",
        "leaveRowDelete",
        "leaveRowsDelete",
      ].includes(action)
    ) {
      const table = await getEmployeeTable(
        spreadsheetId,
        sheetName,
        "A1:Z10000",
      );
      const columnIndexes = getLeaveMonitoringColumnIndexes(table);
      const columnIndex = (field: string): number => {
        const index = columnIndexes.get(field);
        if (index === undefined) {
          throw new HttpError(400, `The ${field.toUpperCase()} column is missing.`);
        }
        return index;
      };
      const sheetId = sheet.sheetId;
      const gridRowCount = sheet.gridProperties?.rowCount;
      if (typeof gridRowCount !== "number") {
        throw new HttpError(500, "Could not read the LEAVE MONITORING tab dimensions.");
      }

      if (action === "leaveRowsDelete") {
        if (!Array.isArray(body.entries) || body.entries.length === 0) {
          throw new HttpError(400, "Select at least one leave entry to delete.");
        }
        if (body.entries.length > 500) {
          throw new HttpError(
            400,
            "Delete no more than 500 leave entries at a time.",
          );
        }
        const empCodeColumnIndex = columnIndex("empcode");
        const entries = body.entries.map((entry) => {
          if (!entry || typeof entry !== "object" || Array.isArray(entry)) {
            throw new HttpError(400, "A selected leave entry is invalid.");
          }
          const selected = entry as Record<string, unknown>;
          const empCode = requireEmployeeCode(selected.empCode);
          const rowIndex = findUniqueRecordRowIndex(
            table.values,
            table.headerRowIndex,
            empCodeColumnIndex,
            empCode,
            parseRecordSnapshot(selected.recordSnapshot),
            "leave entry",
          );
          if (
            rowIndex <= table.headerRowIndex || rowIndex >= table.values.length ||
            rowIndex >= gridRowCount
          ) {
            throw new HttpError(404, "A selected leave entry row is outside the tab.");
          }
          return { empCode, rowIndex };
        });
        const rowIndexes = entries.map(({ rowIndex }) => rowIndex);
        if (new Set(rowIndexes).size !== rowIndexes.length) {
          throw new HttpError(400, "A leave entry was selected more than once.");
        }

        const selectedRows = new Set(rowIndexes);
        const sortedRowIndexes = [...rowIndexes].sort((a, b) => b - a);
        const deleteRequests: Record<string, unknown>[] = sortedRowIndexes.map(
          (rowIndex) => ({
            deleteDimension: {
              range: {
                sheetId,
                dimension: "ROWS",
                startIndex: rowIndex,
                endIndex: rowIndex + 1,
              },
            },
          }),
        );
        const remainingRows = table.values
          .slice(table.headerRowIndex + 1)
          .filter((_, offset) => !selectedRows.has(table.headerRowIndex + 1 + offset));
        let serialNumber = 1;
        const serialRows = remainingRows.map((row) => {
          if (!row.some(hasCellData)) return { values: [{}] };
          return {
            values: [{
              userEnteredValue: { numberValue: serialNumber++ },
            }],
          };
        });
        if (serialRows.length) {
          deleteRequests.push({
            updateCells: {
              range: {
                sheetId,
                startRowIndex: table.headerRowIndex + 1,
                endRowIndex: table.headerRowIndex + 1 + serialRows.length,
                startColumnIndex: columnIndex("no"),
                endColumnIndex: columnIndex("no") + 1,
              },
              rows: serialRows,
              fields: "userEnteredValue",
            },
          });
        }
        await googleApi(
          `spreadsheets/${encodeURIComponent(spreadsheetId)}:batchUpdate`,
          {
            method: "POST",
            body: JSON.stringify({ requests: deleteRequests }),
          },
        );

        const deletedRowNumbers = rowIndexes.map((rowIndex) => rowIndex + 1)
          .sort((a, b) => a - b);
        let notificationWarning = "";
        try {
          const { error: deleteNotificationError } = await adminClient
            .from("leave_approval_notifications")
            .delete()
            .eq("source_spreadsheet_id", spreadsheetId)
            .eq("source_sheet_name", sheetName)
            .in("sheet_row_number", deletedRowNumbers);
          if (deleteNotificationError) throw deleteNotificationError;

          const firstDeletedRowNumber = deletedRowNumbers[0];
          const { data: shiftedNotifications, error: shiftedQueryError } =
            await adminClient
              .from("leave_approval_notifications")
              .select("id, sheet_row_number")
              .eq("source_spreadsheet_id", spreadsheetId)
              .eq("source_sheet_name", sheetName)
              .gt("sheet_row_number", firstDeletedRowNumber)
              .order("sheet_row_number", { ascending: true })
              .order("id", { ascending: true });
          if (shiftedQueryError) throw shiftedQueryError;

          for (const notification of shiftedNotifications || []) {
            const shiftCount = deletedRowNumbers.filter((rowNumber) =>
              rowNumber < notification.sheet_row_number
            ).length;
            if (!shiftCount) continue;
            const { error: shiftError } = await adminClient
              .from("leave_approval_notifications")
              .update({
                sheet_row_number: notification.sheet_row_number - shiftCount,
              })
              .eq("id", notification.id);
            if (shiftError) throw shiftError;
          }
        } catch (error) {
          console.error(
            "Leave entries deleted, but pending notifications could not be synchronized:",
            error,
          );
          notificationWarning =
            "The leave entries were deleted, but pending notifications could not be updated.";
        }
        return jsonResponse({
          deletedCount: rowIndexes.length,
          ...(notificationWarning ? { notificationWarning } : {}),
        });
      }

      let resolvedRowIndex: number | null = null;
      if (action === "leaveRowDelete" || action === "leaveRowUpdate") {
        const expectedEmpCode = requireEmployeeCode(body.empCode);
        resolvedRowIndex = findUniqueRecordRowIndex(
          table.values,
          table.headerRowIndex,
          columnIndex("empcode"),
          expectedEmpCode,
          parseRecordSnapshot(body.recordSnapshot),
          "leave entry",
        );
        const rowIndex = resolvedRowIndex;
        const rowNumber = rowIndex + 1;

        if (action === "leaveRowDelete") {
          if (rowIndex >= gridRowCount) {
            throw new HttpError(404, "That leave entry row is outside the tab.");
          }
          const deleteRequests: Record<string, unknown>[] = [{
            deleteDimension: {
              range: {
                sheetId,
                dimension: "ROWS",
                startIndex: rowIndex,
                endIndex: rowIndex + 1,
              },
            },
          }];
          let serialNumber = 1;
          for (
            let currentIndex = table.headerRowIndex + 1;
            currentIndex < table.values.length;
            currentIndex++
          ) {
            if (currentIndex === rowIndex) continue;
            if (!(table.values[currentIndex] || []).some(hasCellData)) continue;
            const targetIndex = currentIndex > rowIndex
              ? currentIndex - 1
              : currentIndex;
            deleteRequests.push({
              updateCells: {
                range: {
                  sheetId,
                  startRowIndex: targetIndex,
                  endRowIndex: targetIndex + 1,
                  startColumnIndex: columnIndex("no"),
                  endColumnIndex: columnIndex("no") + 1,
                },
                rows: [{
                  values: [{ userEnteredValue: { numberValue: serialNumber } }],
                }],
                fields: "userEnteredValue",
              },
            });
            serialNumber += 1;
          }
          await googleApi(
            `spreadsheets/${encodeURIComponent(spreadsheetId)}:batchUpdate`,
            {
              method: "POST",
              body: JSON.stringify({ requests: deleteRequests }),
            },
          );
          let notificationWarning = "";
          try {
            const { error: deleteNotificationError } = await adminClient
              .from("leave_approval_notifications")
              .delete()
              .eq("source_spreadsheet_id", spreadsheetId)
              .eq("source_sheet_name", sheetName)
              .eq("sheet_row_number", rowNumber);
            if (deleteNotificationError) throw deleteNotificationError;

            const { data: shiftedNotifications, error: shiftedQueryError } =
              await adminClient
                .from("leave_approval_notifications")
                .select("id, sheet_row_number")
                .eq("source_spreadsheet_id", spreadsheetId)
                .eq("source_sheet_name", sheetName)
                .gt("sheet_row_number", rowNumber)
                .order("sheet_row_number", { ascending: true })
                .order("id", { ascending: true });
            if (shiftedQueryError) throw shiftedQueryError;

            for (const notification of shiftedNotifications || []) {
              const { error: shiftError } = await adminClient
                .from("leave_approval_notifications")
                .update({
                  sheet_row_number: notification.sheet_row_number - 1,
                })
                .eq("id", notification.id);
              if (shiftError) throw shiftError;
            }
          } catch (error) {
            console.error(
              "Leave entry deleted, but pending notifications could not be synchronized:",
              error,
            );
            notificationWarning =
              "The leave entry was deleted, but pending notifications could not be updated.";
          }
          return jsonResponse({
            deleted: true,
            rowNumber,
            ...(notificationWarning ? { notificationWarning } : {}),
          });
        }
      }

      const isAppend = action === "leaveRowAppend";
      const dropdownOptions = await getDashboardDropdownOptions(
        normalizeHeader(assignment.category),
        spreadsheetId,
      );
      const changes = parseChanges(
        body.changes,
        leaveMonitoringEditableFields,
        dropdownOptions.options,
        dropdownOptions.hiddenOptions,
      );
      const isMasterAdmin = profile.role === "master_admin";
      if (
        !isMasterAdmin &&
        changes.some((change) => leaveMonitoringAdminFields.has(change.field))
      ) {
        throw new HttpError(
          403,
          "Only a master administrator can edit leave approval or status fields.",
        );
      }
      const leaveDropdownDefaults: Record<string, string[]> = {
        leavetype: leaveMonitoringLeaveTypes,
        approvebyint: leaveMonitoringApprovers,
      };
      for (const change of changes) {
        const defaults = leaveDropdownDefaults[change.field];
        if (!defaults || !change.value) continue;
        const availableOptions = getActiveDropdownValues(
          change.field,
          defaults,
          dropdownOptions,
        );
        if (
          !availableOptions.some((option) =>
            option.trim().toUpperCase() === change.value.trim().toUpperCase()
          )
        ) {
          throw new HttpError(
            400,
            `Choose an available ${leaveMonitoringHeaders[columnIndex(change.field)]} option.`,
          );
        }
      }
      if (!isAppend && !changes.length) {
        return jsonResponse({ unchanged: true });
      }
      const changesByField = new Map(
        changes.map(({ field, value }) => [field, value]),
      );
      if (isAppend && !isMasterAdmin) {
        changesByField.set("status", "PENDING");
      }
      const rowIndex = isAppend
        ? nextAvailableRowIndex(table)
        : resolvedRowIndex;
      if (rowIndex === null) {
        throw new HttpError(500, "Could not resolve the selected leave entry.");
      }
      const currentRow = isAppend ? [] : table.values[rowIndex] || [];
      const getValue = (field: string): string => {
        if (changesByField.has(field)) return changesByField.get(field)!;
        return String(currentRow[columnIndex(field)] ?? "").trim();
      };
      const employeeCode = requireEmployeeCode(getValue("empcode"));
      let employeeDetails: {
        fullname: string;
        sectionbldg: string;
        position: string;
      } | null = null;
      if (isAppend || changesByField.has("empcode")) {
        const lookup = await findLeaveMonitoringEmployee(employeeCode);
        if (!lookup.found) {
          throw new HttpError(
            404,
            `Employee code "${employeeCode}" was not found in MASTERLIST TEMPLATE.`,
          );
        }
        employeeDetails = lookup.employee;
        changesByField.set("fullname", employeeDetails.fullname.toUpperCase());
        changesByField.set(
          "sectionbldg",
          employeeDetails.sectionbldg.toUpperCase(),
        );
        changesByField.set("position", employeeDetails.position.toUpperCase());
      }
      const requiredFields = [
        "empcode",
        "fullname",
        "sectionbldg",
        "position",
        "leavetype",
        "datefiled",
        "leavestart",
        "leaveend",
        "status",
      ];
      if (isMasterAdmin) requiredFields.push("approvebyint");
      for (const field of requiredFields) {
        if (!getValue(field)) {
          throw new HttpError(
            400,
            `Enter ${leaveMonitoringHeaders[columnIndex(field)]}.`,
          );
        }
      }

      const dateSerial = (field: string): number => {
        if (isAppend || changesByField.has(field)) {
          return masterlistDateSerial(getValue(field));
        }
        const serial = attendanceHeaderDateSerial(
          currentRow[columnIndex(field)],
        );
        if (serial === null) {
          throw new HttpError(
            400,
            `Enter a valid ${leaveMonitoringHeaders[columnIndex(field)]}.`,
          );
        }
        return serial;
      };
      const dateFiledSerial = dateSerial("datefiled");
      const leaveStartSerial = dateSerial("leavestart");
      const leaveEndSerial = dateSerial("leaveend");
      if (leaveEndSerial < leaveStartSerial) {
        throw new HttpError(400, "LEAVE END must be on or after LEAVE START.");
      }
      const leaveDays = leaveEndSerial - leaveStartSerial + 1;
      const status = getValue("status").trim().toUpperCase();
      if (!leaveMonitoringStatusOptions.has(status)) {
        throw new HttpError(400, "Choose a valid leave status.");
      }
      changesByField.set("status", status);

      const dateSerials = new Map([
        ["datefiled", dateFiledSerial],
        ["leavestart", leaveStartSerial],
        ["leaveend", leaveEndSerial],
      ]);
      const dateFields = new Set(dateSerials.keys());
      const dateFormat = {
        numberFormat: { type: "DATE", pattern: "yyyy-mm-dd" },
      };
      const requests: Record<string, unknown>[] = [];
      if (isAppend) {
        if (rowIndex >= gridRowCount) {
          requests.push({
            appendDimension: {
              sheetId,
              dimension: "ROWS",
              length: rowIndex + 1 - gridRowCount,
            },
          });
        }
        const serialNumber = table.values
          .slice(table.headerRowIndex + 1)
          .filter((row) => row.some(hasCellData)).length + 1;
        const rowValues = leaveMonitoringHeaders.map((header) => {
          const field = normalizeHeader(header);
          if (field === "no") {
            return { userEnteredValue: { numberValue: serialNumber } };
          }
          if (field === "noofdays") {
            return { userEnteredValue: { numberValue: leaveDays } };
          }
          if (dateFields.has(field)) {
            return {
              userEnteredValue: { numberValue: dateSerials.get(field) },
            };
          }
          return {
            userEnteredValue: { stringValue: getValue(field) },
          };
        });
        requests.push({
          updateCells: {
            start: { sheetId, rowIndex, columnIndex: 0 },
            rows: [{ values: rowValues }],
            fields: "userEnteredValue",
          },
        });
      } else {
        changesByField.set("noofdays", String(leaveDays));
        for (const [field, value] of changesByField) {
          const index = columnIndex(field);
          const userEnteredValue = field === "noofdays"
            ? { numberValue: leaveDays }
            : dateFields.has(field)
            ? { numberValue: dateSerials.get(field) }
            : { stringValue: value };
          requests.push({
            updateCells: {
              range: {
                sheetId,
                startRowIndex: rowIndex,
                endRowIndex: rowIndex + 1,
                startColumnIndex: index,
                endColumnIndex: index + 1,
              },
              rows: [{ values: [{ userEnteredValue }] }],
              fields: "userEnteredValue",
            },
          });
        }
      }
      for (const field of dateSerials.keys()) {
        const index = columnIndex(field);
        requests.push({
          repeatCell: {
            range: {
              sheetId,
              startRowIndex: rowIndex,
              endRowIndex: rowIndex + 1,
              startColumnIndex: index,
              endColumnIndex: index + 1,
            },
            cell: { userEnteredFormat: dateFormat },
            fields: "userEnteredFormat.numberFormat",
          },
        });
      }
      await googleApi(
        `spreadsheets/${encodeURIComponent(spreadsheetId)}:batchUpdate`,
        {
          method: "POST",
          body: JSON.stringify({ requests }),
        },
      );
      let notificationWarning = "";
      let notificationSent = false;
      if ((isAppend && status === "PENDING") || (!isAppend && isMasterAdmin)) {
        try {
          if (status !== "PENDING") {
            const { error: deleteNotificationError } = await adminClient
              .from("leave_approval_notifications")
              .delete()
              .eq("source_spreadsheet_id", spreadsheetId)
              .eq("source_sheet_name", sheetName)
              .eq("sheet_row_number", rowIndex + 1);
            if (deleteNotificationError) throw deleteNotificationError;
          } else {
            const { data: masterAdmins, error: masterAdminsError } =
              await adminClient
                .from("profiles")
                .select("id")
                .eq("role", "master_admin");
            if (masterAdminsError) {
              throw masterAdminsError;
            }
            if (!masterAdmins?.length) {
              notificationWarning =
                "The leave request was saved, but no master administrator account was found to notify.";
            } else {
              const { error: notificationUpsertError } = await adminClient
                .from("leave_approval_notifications")
                .upsert(
                  masterAdmins.map(({ id }) => ({
                    admin_user_id: id,
                    requester_user_id: user.id,
                    source_spreadsheet_id: spreadsheetId,
                    source_sheet_name: sheetName,
                    sheet_row_number: rowIndex + 1,
                    employee_code: employeeCode,
                    employee_name: getValue("fullname"),
                    leave_type: getValue("leavetype"),
                    leave_start: googleDateIso(leaveStartSerial) ??
                      getValue("leavestart"),
                  })),
                  {
                    onConflict:
                      "admin_user_id,source_spreadsheet_id,source_sheet_name,sheet_row_number",
                  },
                );
              if (notificationUpsertError) throw notificationUpsertError;
              notificationSent = isAppend;
            }
          }
        } catch (error) {
          console.error(
            "Leave entry saved, but pending notifications could not be synchronized:",
            error,
          );
          notificationWarning =
            "The leave entry was saved, but master-admin notifications could not be synchronized.";
        }
      }
      return jsonResponse({
        saved: true,
        rowNumber: rowIndex + 1,
        ...(notificationSent ? { notificationSent: true } : {}),
        ...(notificationWarning ? { notificationWarning } : {}),
        ...(employeeDetails ? { employee: employeeDetails } : {}),
      });
    }

    if (
      action === "attendanceRelieverRowAppend" ||
      action === "attendanceRelieverRowUpdate" ||
      action === "attendanceRelieverRowDelete"
    ) {
      const sheetLabel = "ATTENDANCE RELIEVER";
      const table = await getEmployeeTable(
        spreadsheetId,
        sheetName,
        "A1:ZZ10000",
      );
      const empCodeColumnIndex = plantillaColumnIndex(
        table,
        ["EMPCODE", "EMPLOYEE CODE", "EMP CODE"],
        "EMPCODE",
        sheetLabel,
      );
      const fullNameColumnIndex = plantillaColumnIndex(
        table,
        ["FULL NAME", "FULLNAME", "EMPLOYEE NAME", "NAME"],
        "FULL NAME",
        sheetLabel,
      );
      const areaColumnIndex = plantillaColumnIndex(
        table,
        ["AREA ASSIGNMENT/SECTION", "AREA ASSIGNMENT", "AREA", "SECTION"],
        "AREA ASSIGNMENT/SECTION",
        sheetLabel,
      );
      const positionColumnIndex = plantillaColumnIndex(
        table,
        ["POSITION"],
        "POSITION",
        sheetLabel,
      );
      const statusColumnIndex = optionalPlantillaColumnIndex(
        table,
        ["STATUS"],
        "STATUS",
        sheetLabel,
      );
      const postingColumnIndex = optionalPlantillaColumnIndex(
        table,
        ["POSTING/NON-POSTING", "POSTING"],
        "POSTING/NON-POSTING",
        sheetLabel,
      );
      const editableColumnIndexes = new Map<string, number>([
        ["areaassignmentsection", areaColumnIndex],
        ["position", positionColumnIndex],
      ]);
      if (statusColumnIndex >= 0) {
        editableColumnIndexes.set("status", statusColumnIndex);
      }
      if (postingColumnIndex >= 0) {
        editableColumnIndexes.set("posting", postingColumnIndex);
      }

      if (action === "attendanceRelieverRowAppend") {
        const changes = parsePlantillaRowChanges(
          body.changes,
          new Set([
            "empcode",
            "fullname",
            ...editableColumnIndexes.keys(),
          ]),
        );
        const valueFor = (field: string) =>
          changes.find((change) => change.field === field)?.value || "";
        const empCode = requireEmployeeCode(valueFor("empcode"));
        const fullname = valueFor("fullname");
        const area = valueFor("areaassignmentsection");
        const position = valueFor("position");
        const status = valueFor("status");
        const posting = valueFor("posting");
        if (
          !fullname ||
          !area ||
          !position ||
          (statusColumnIndex >= 0 && !status) ||
          (postingColumnIndex >= 0 && !posting)
        ) {
          throw new HttpError(
            400,
            "FULL NAME, AREA ASSIGNMENT/SECTION, POSITION, and any available STATUS or POSTING fields are required.",
          );
        }
        if (matchingEmployeeRows(table, empCode).length) {
          throw new HttpError(409, "That EMPCODE is already in use.");
        }
        const rowIndex = table.values.length;
        const rowCount = sheet.gridProperties?.rowCount;
        if (typeof rowCount !== "number") {
          throw new HttpError(
            500,
            "Could not determine the ATTENDANCE RELIEVER tab row count.",
          );
        }
        const requests: Record<string, unknown>[] = [];
        if (rowIndex >= rowCount) {
          requests.push({
            appendDimension: {
              sheetId: sheet.sheetId,
              dimension: "ROWS",
              length: rowIndex - rowCount + 1,
            },
          });
        }
        const valuesToWrite: Array<[number, string]> = [
          [empCodeColumnIndex, empCode],
          [fullNameColumnIndex, fullname],
          [areaColumnIndex, area],
          [positionColumnIndex, position],
        ];
        if (statusColumnIndex >= 0) {
          valuesToWrite.push([statusColumnIndex, status]);
        }
        if (postingColumnIndex >= 0) {
          valuesToWrite.push([postingColumnIndex, posting]);
        }
        for (const [columnIndex, value] of valuesToWrite) {
          requests.push({
            updateCells: {
              range: {
                sheetId: sheet.sheetId,
                startRowIndex: rowIndex,
                endRowIndex: rowIndex + 1,
                startColumnIndex: columnIndex,
                endColumnIndex: columnIndex + 1,
              },
              rows: [{ values: [{ userEnteredValue: { stringValue: value } }] }],
              fields: "userEnteredValue",
            },
          });
        }
        const result = await updateAttendanceSheetCopies(
          spreadsheetId,
          assignment.spreadsheet_name,
          sheetName,
          sheet.sheetId,
          requests,
        );
        return jsonResponse({ ...result, rowNumber: rowIndex + 1 });
      }

      if (action === "attendanceRelieverRowUpdate") {
        const changes = parsePlantillaRowChanges(
          body.changes,
          new Set(editableColumnIndexes.keys()),
        );
        if (changes.some((change) => !change.value)) {
          throw new HttpError(400, "A selected employee field cannot be blank.");
        }
        const empCode = requireEmployeeCode(body.empCode);
        const rowIndex = uniqueEmployeeRow(table, empCode);
        const requests = changes.map((change) => {
          const columnIndex = editableColumnIndexes.get(change.field);
          if (columnIndex === undefined) {
            throw new HttpError(400, "Choose valid employee fields.");
          }
          return {
            updateCells: {
              range: {
                sheetId: sheet.sheetId,
                startRowIndex: rowIndex,
                endRowIndex: rowIndex + 1,
                startColumnIndex: columnIndex,
                endColumnIndex: columnIndex + 1,
              },
              rows: [{
                values: [{
                  userEnteredValue: { stringValue: change.value },
                }],
              }],
              fields: "userEnteredValue",
            },
          };
        });
        const result = requests.length
          ? await updateAttendanceSheetCopies(
            spreadsheetId,
            assignment.spreadsheet_name,
            sheetName,
            sheet.sheetId,
            requests,
          )
          : { unchanged: true };
        return jsonResponse(result);
      }

      const empCode = requireEmployeeCode(body.empCode);
      const rowIndex = uniqueEmployeeRow(table, empCode);
      if (empCodeColumnIndex < 1) {
        throw new HttpError(
          400,
          "The ATTENDANCE RELIEVER EMPCODE must be in column B or later to remove data starting in column B.",
        );
      }
      const result = await updateAttendanceSheetCopies(
        spreadsheetId,
        assignment.spreadsheet_name,
        sheetName,
        sheet.sheetId,
        [{
          repeatCell: {
            range: {
              sheetId: sheet.sheetId,
              startRowIndex: rowIndex,
              endRowIndex: rowIndex + 1,
              startColumnIndex: 1,
              endColumnIndex: table.headers.length,
            },
            cell: {},
            fields: "userEnteredValue",
          },
        }],
      );
      return jsonResponse(result);
    }

    if (
      action === "plantillaRowAppend" ||
      action === "plantillaRowUpdate" ||
      action === "plantillaRowDelete"
    ) {
      const table = await getEmployeeTable(
        spreadsheetId,
        sheetName,
        "A1:ZZ10000",
      );
      const empCodeColumnIndex = plantillaColumnIndex(
        table,
        ["EMPCODE", "EMPLOYEE CODE", "EMP CODE"],
        "EMPCODE",
      );
      const fullNameColumnIndex = plantillaColumnIndex(
        table,
        ["FULL NAME", "FULLNAME", "EMPLOYEE NAME", "NAME"],
        "FULL NAME",
      );
      const statusColumnIndex = plantillaColumnIndex(
        table,
        ["STATUS"],
        "STATUS",
      );
      const postingColumnIndex = plantillaColumnIndex(
        table,
        ["POSTING/NON-POSTING", "POSTING"],
        "POSTING/NON-POSTING",
      );
      const areaColumnIndex = plantillaColumnIndex(
        table,
        ["AREA ASSIGNMENT/SECTION", "AREA ASSIGNMENT", "AREA", "SECTION"],
        "AREA ASSIGNMENT/SECTION",
      );
      const positionColumnIndex = plantillaColumnIndex(
        table,
        ["POSITION"],
        "POSITION",
      );

      if (action === "plantillaRowAppend") {
        const changes = parsePlantillaRowChanges(
          body.changes,
          new Set([
            "empcode",
            "fullname",
            "status",
            "posting",
            "areaassignmentsection",
            "position",
          ]),
        );
        const valueFor = (field: string) =>
          changes.find((change) => change.field === field)?.value || "";
        const empCode = requireEmployeeCode(valueFor("empcode"));
        const fullname = valueFor("fullname");
        const status = valueFor("status");
        const posting = valueFor("posting");
        const area = valueFor("areaassignmentsection");
        const position = valueFor("position");
        if (!fullname || !status || !posting || !area || !position) {
          throw new HttpError(
            400,
            "FULL NAME, STATUS, POSTING/NON-POSTING, AREA ASSIGNMENT/SECTION, and POSITION are required.",
          );
        }
        if (matchingEmployeeRows(table, empCode).length) {
          throw new HttpError(409, "That EMPCODE is already in use.");
        }
        const rowIndex = table.values.length;
        const rowCount = sheet.gridProperties?.rowCount;
        if (typeof rowCount !== "number") {
          throw new HttpError(
            500,
            "Could not determine the ATTENDANCE CROSS TRAINING tab row count.",
          );
        }
        const requests: Record<string, unknown>[] = [];
        if (rowIndex >= rowCount) {
          requests.push({
            appendDimension: {
              sheetId: sheet.sheetId,
              dimension: "ROWS",
              length: rowIndex - rowCount + 1,
            },
          });
        }
        for (const [columnIndex, value] of [
          [empCodeColumnIndex, empCode],
          [fullNameColumnIndex, fullname],
          [statusColumnIndex, status],
          [postingColumnIndex, posting],
          [areaColumnIndex, area],
          [positionColumnIndex, position],
        ] as Array<[number, string]>) {
          requests.push({
            updateCells: {
              range: {
                sheetId: sheet.sheetId,
                startRowIndex: rowIndex,
                endRowIndex: rowIndex + 1,
                startColumnIndex: columnIndex,
                endColumnIndex: columnIndex + 1,
              },
              rows: [{ values: [{ userEnteredValue: { stringValue: value } }] }],
              fields: "userEnteredValue",
            },
          });
        }
        const result = await updateAttendanceSheetCopies(
          spreadsheetId,
          assignment.spreadsheet_name,
          sheetName,
          sheet.sheetId,
          requests,
        );
        return jsonResponse({ ...result, rowNumber: rowIndex + 1 });
      }

      if (action === "plantillaRowUpdate") {
        const changes = parsePlantillaRowChanges(
          body.changes,
          new Set([
            "status",
            "posting",
            "areaassignmentsection",
            "position",
          ]),
        );
        if (changes.some((change) => !change.value)) {
          throw new HttpError(
            400,
            "A selected employee field cannot be blank.",
          );
        }
        const empCode = requireEmployeeCode(body.empCode);
        const rowIndex = uniqueEmployeeRow(table, empCode);
        const requests = changes.map((change) => ({
          updateCells: {
            range: {
              sheetId: sheet.sheetId,
              startRowIndex: rowIndex,
              endRowIndex: rowIndex + 1,
              startColumnIndex: change.field === "position"
                ? positionColumnIndex
                : change.field === "areaassignmentsection"
                ? areaColumnIndex
                : change.field === "posting"
                ? postingColumnIndex
                : statusColumnIndex,
              endColumnIndex: change.field === "position"
                ? positionColumnIndex + 1
                : change.field === "areaassignmentsection"
                ? areaColumnIndex + 1
                : change.field === "posting"
                ? postingColumnIndex + 1
                : statusColumnIndex + 1,
            },
            rows: [{
              values: [{
                userEnteredValue: { stringValue: change.value },
              }],
            }],
            fields: "userEnteredValue",
          },
        }));
        const result = requests.length
          ? await updateAttendanceSheetCopies(
            spreadsheetId,
            assignment.spreadsheet_name,
            sheetName,
            sheet.sheetId,
            requests,
          )
          : { unchanged: true };
        return jsonResponse(result);
      }

      const empCode = requireEmployeeCode(body.empCode);
      const rowIndex = uniqueEmployeeRow(table, empCode);
      if (empCodeColumnIndex < 1) {
        throw new HttpError(
          400,
          "The ATTENDANCE CROSS TRAINING EMPCODE must be in column B or later to remove data starting in column B.",
        );
      }
      const result = await updateAttendanceSheetCopies(
        spreadsheetId,
        assignment.spreadsheet_name,
        sheetName,
        sheet.sheetId,
        [{
          repeatCell: {
            range: {
              sheetId: sheet.sheetId,
              startRowIndex: rowIndex,
              endRowIndex: rowIndex + 1,
              startColumnIndex: 1,
              endColumnIndex: table.headers.length,
            },
            cell: {},
            fields: "userEnteredValue",
          },
        }],
      );
      return jsonResponse(result);
    }

    if (
      [
        "masterlistFields",
        "masterlistRegularize",
        "masterlistRowAppend",
        "masterlistRowUpdate",
        "masterlistInactiveRowUpdate",
      ].includes(action)
    ) {
      const table = await getEmployeeTable(
        spreadsheetId,
        sheetName,
        "A1:AQ",
      );
      const headerIndexes = getMasterlistHeaderIndexes(table.headers);
      if (action === "masterlistFields") {
        return jsonResponse({ headers: table.headers });
      }

      if (action === "masterlistRegularize") {
        const today = typeof body.today === "string" ? body.today : "";
        const cutoffSerial = masterlistSixMonthCutoffSerial(today);
        const findColumn = (aliases: string[], label: string) => {
          const matches = table.headers.flatMap((header, index) =>
            aliases.includes(normalizeHeader(header)) ? [index] : []
          );
          if (matches.length !== 1) {
            throw new HttpError(
              400,
              `The MASTERLIST TEMPLATE sheet must contain exactly one ${label} column.`,
            );
          }
          return matches[0];
        };
        const hireDateColumn = findColumn(
          ["datehired", "dateofhire", "hiringdate"],
          "DATE HIRED",
        );
        const statusColumn = findColumn(
          ["empstatus", "employeestatus", "employmentstatus"],
          "EMP STATUS",
        );
        const requests: Record<string, unknown>[] = [];
        for (
          let rowIndex = table.headerRowIndex + 1;
          rowIndex < table.values.length;
          rowIndex++
        ) {
          const row = table.values[rowIndex] || [];
          if (!String(row[table.empCodeColumnIndex] ?? "").trim()) continue;
          const hireDateSerial = attendanceHeaderDateSerial(row[hireDateColumn]);
          if (
            hireDateSerial === null ||
            hireDateSerial > cutoffSerial ||
            String(row[statusColumn] ?? "").trim() === "REGULAR"
          ) {
            continue;
          }
          requests.push({
            updateCells: {
              range: {
                sheetId: sheet.sheetId,
                startRowIndex: rowIndex,
                endRowIndex: rowIndex + 1,
                startColumnIndex: statusColumn,
                endColumnIndex: statusColumn + 1,
              },
              rows: [{
                values: [{ userEnteredValue: { stringValue: "REGULAR" } }],
              }],
              fields: "userEnteredValue",
            },
          });
        }
        if (!requests.length) return jsonResponse({ updatedRows: 0 });
        await googleApi(
          `spreadsheets/${encodeURIComponent(spreadsheetId)}:batchUpdate`,
          {
            method: "POST",
            body: JSON.stringify({ requests }),
          },
        );
        return jsonResponse({ updatedRows: requests.length });
      }

      if (action === "masterlistRowAppend") {
      if (!Array.isArray(body.changes) || body.changes.length > table.headers.length) {
        throw new HttpError(400, "Choose valid Masterlist fields.");
      }
      const changes: Array<EditableChange & { columnIndex: number }> = [];
      const dashboardDropdownOptions = await getDashboardDropdownOptions(
        normalizeHeader(assignment.category),
        spreadsheetId,
      );
      const sharedDropdownOptions = dashboardDropdownOptions.options;
      const seenFields = new Set<string>();
      for (const entry of body.changes) {
        if (!entry || typeof entry !== "object" || Array.isArray(entry)) {
          throw new HttpError(400, "Each change must contain a field and text value.");
        }
        const change = entry as { field?: unknown; value?: unknown };
        const field = normalizeHeader(change.field);
        const columnIndex = headerIndexes.get(field);
        if (
          !field ||
          !masterlistNewEntryFields.has(field) ||
          field === "no" ||
          columnIndex === undefined ||
          seenFields.has(field)
        ) {
          throw new HttpError(400, "Choose each Masterlist field only once.");
        }
        if (typeof change.value !== "string" || change.value.length > 5000) {
          throw new HttpError(400, "Field values must be text up to 5000 characters.");
        }
        seenFields.add(field);
        const value = change.value.trim();
        if (!value) continue;
        const dropdownField = field === "position"
          ? "position"
          : ["area", "areaassignmentsection", "areaassignment", "section"]
          .includes(field)
          ? "area"
          : field;
        if (
          !masterlistRecordStatusFields.has(field) &&
          dashboardDropdownOptions.hiddenOptions[dropdownField]?.includes(
            value.toUpperCase(),
          )
        ) {
          throw new HttpError(400, "Choose an option that is still available.");
        }
        if (
          masterlistStatusFields.has(field) &&
          (
            masterlistRecordStatusFields.has(field)
              ? !masterlistRecordStatusOptions.has(value.toUpperCase())
              : (
                !masterlistStatusOptions.has(value.toUpperCase()) &&
                !sharedDropdownOptions[field]?.includes(value.toUpperCase()) ||
                dashboardDropdownOptions.hiddenOptions[field]?.includes(
                  value.toUpperCase(),
                )
              )
          )
        ) {
          throw new HttpError(
            400,
            masterlistRecordStatusFields.has(field)
              ? "Choose ACTIVE or SEPARATED for STATUS."
              : "Choose a valid EMP STATUS option.",
          );
        }
        changes.push({
          field,
          value: isMasterlistDateField(field)
            ? value
            : field === "empcode"
            ? requireEmployeeCode(value)
            : value.toUpperCase(),
          columnIndex,
        });
      }

      const empCode = requireEmployeeCode(
        changes.find((change) => change.field === "empcode")?.value,
      );
      if (!changes.some((change) => change.field === "fullname")) {
        throw new HttpError(400, "FULL NAME is required when adding a Masterlist entry.");
      }
      if (matchingEmployeeRows(table, empCode).length) {
        throw new HttpError(409, "That EMPCODE is already in use.");
      }

      let lastDataRowIndex = table.headerRowIndex;
      for (
        let rowIndex = table.headerRowIndex + 1;
        rowIndex < table.values.length;
        rowIndex++
      ) {
        const row = table.values[rowIndex] || [];
        const hasEmployeeCode = Boolean(
          String(row[table.empCodeColumnIndex] ?? "").trim(),
        );
        if (hasEmployeeCode) {
          lastDataRowIndex = rowIndex;
        }
      }
      const rowIndex = lastDataRowIndex + 1;
      const rowCount = sheet.gridProperties?.rowCount;
      if (typeof rowCount !== "number") {
        throw new HttpError(
          500,
          "Could not determine the MASTERLIST TEMPLATE sheet row count.",
        );
      }
      const requests: Record<string, unknown>[] = [];
      if (rowIndex >= rowCount) {
        requests.push({
          appendDimension: {
            sheetId: sheet.sheetId,
            dimension: "ROWS",
            length: rowIndex - rowCount + 1,
          },
        });
      }
      for (const change of changes) {
        const isDate = isMasterlistDateField(change.field);
        const userEnteredValue = isDate
          ? { numberValue: masterlistDateSerial(change.value) }
          : { stringValue: change.value };
        requests.push({
          updateCells: {
            range: {
              sheetId: sheet.sheetId,
              startRowIndex: rowIndex,
              endRowIndex: rowIndex + 1,
              startColumnIndex: change.columnIndex,
              endColumnIndex: change.columnIndex + 1,
            },
            rows: [{
              values: [{
                userEnteredValue,
                ...(isDate
                  ? {
                    userEnteredFormat: {
                      numberFormat: {
                        type: "DATE",
                        pattern: dashboardDateNumberFormat,
                      },
                    },
                  }
                  : {}),
              }],
            }],
            fields: isDate
              ? "userEnteredValue,userEnteredFormat.numberFormat"
              : "userEnteredValue",
          },
        });
      }
      const result = await googleApi(
        `spreadsheets/${encodeURIComponent(spreadsheetId)}:batchUpdate`,
        {
          method: "POST",
          body: JSON.stringify({ requests }),
        },
      );
      return jsonResponse({ ...result, rowNumber: rowIndex + 1 });
      }

      if (!Array.isArray(body.changes) || body.changes.length > table.headers.length) {
        throw new HttpError(400, "Choose valid Masterlist fields.");
      }
      const changes: Array<EditableChange & { columnIndex: number }> = [];
      const editableFields = action === "masterlistInactiveRowUpdate"
        ? masterlistInactiveEditFields
        : masterlistEditFields;
      const dashboardDropdownOptions: DashboardDropdownOptions =
        action === "masterlistRowUpdate"
        ? await getDashboardDropdownOptions(
          normalizeHeader(assignment.category),
          spreadsheetId,
        )
        : { options: {}, hiddenOptions: {} };
      const sharedDropdownOptions = dashboardDropdownOptions.options;
      const seenFields = new Set<string>();
      for (const entry of body.changes) {
        if (!entry || typeof entry !== "object" || Array.isArray(entry)) {
          throw new HttpError(400, "Each change must contain a field and text value.");
        }
        const change = entry as { field?: unknown; value?: unknown };
        const field = normalizeHeader(change.field);
        const columnIndex = headerIndexes.get(field);
        if (
          !field ||
          (
            !editableFields.has(field) &&
            !(
              action === "masterlistRowUpdate" &&
              columnIndex === masterlistRecordStatusColumnIndex
            )
          ) ||
          field === "no" ||
          field === "empcode" ||
          columnIndex === undefined ||
          seenFields.has(field)
        ) {
          throw new HttpError(400, "Choose each editable Masterlist field only once.");
        }
        if (typeof change.value !== "string" || change.value.length > 5000) {
          throw new HttpError(400, "Field values must be text up to 5000 characters.");
        }
        seenFields.add(field);
        const value = change.value.trim();
        const isRecordStatusField =
          masterlistRecordStatusFields.has(field) ||
          columnIndex === masterlistRecordStatusColumnIndex;
        const dropdownField = field === "position"
          ? "position"
          : ["area", "areaassignmentsection", "areaassignment", "section"]
          .includes(field)
          ? "area"
          : field;
        if (
          action === "masterlistRowUpdate" &&
          !isRecordStatusField &&
          dashboardDropdownOptions.hiddenOptions[dropdownField]?.includes(
            value.toUpperCase(),
          )
        ) {
          throw new HttpError(400, "Choose an option that is still available.");
        }
        if (
          action === "masterlistRowUpdate" &&
          (
            masterlistStatusFields.has(field) ||
            columnIndex === masterlistRecordStatusColumnIndex
          ) &&
          (
            isRecordStatusField
              ? !masterlistRecordStatusOptions.has(value.toUpperCase())
              : (
                !masterlistStatusOptions.has(value.toUpperCase()) &&
                !sharedDropdownOptions[field]?.includes(value.toUpperCase()) ||
                dashboardDropdownOptions.hiddenOptions[field]?.includes(
                  value.toUpperCase(),
                )
              )
          )
        ) {
          throw new HttpError(
            400,
            isRecordStatusField
              ? "Choose ACTIVE or SEPARATED for STATUS."
              : "Choose a valid EMP STATUS option.",
          );
        }
        changes.push({
          field,
          value: isMasterlistDateField(field) ? value : value.toUpperCase(),
          columnIndex,
        });
      }

      const empCode = requireEmployeeCode(body.empCode);
      const matches = matchingEmployeeRows(table, empCode);
      if (matches.length !== 1) {
        throw new HttpError(
          matches.length ? 409 : 404,
          matches.length
            ? "That EMPCODE matches more than one Masterlist entry."
            : "That Masterlist entry could not be found.",
        );
      }
      const rowIndex = matches[0];
      if (!changes.length) return jsonResponse({ unchanged: true });
      const requests = changes.map((change) => {
        const isDate = isMasterlistDateField(change.field);
        const userEnteredValue = !change.value
          ? { stringValue: "" }
          : isDate
          ? { numberValue: masterlistDateSerial(change.value) }
          : { stringValue: change.value };
        return {
          updateCells: {
            range: {
              sheetId: sheet.sheetId,
              startRowIndex: rowIndex,
              endRowIndex: rowIndex + 1,
              startColumnIndex: change.columnIndex,
              endColumnIndex: change.columnIndex + 1,
            },
            rows: [{
              values: [{
                userEnteredValue,
                ...(isDate && change.value
                  ? {
                    userEnteredFormat: {
                      numberFormat: {
                        type: "DATE",
                        pattern: dashboardDateNumberFormat,
                      },
                    },
                  }
                  : {}),
              }],
            }],
            fields: isDate && change.value
              ? "userEnteredValue,userEnteredFormat.numberFormat"
              : "userEnteredValue",
          },
        };
      });
      const result = await googleApi(
        `spreadsheets/${encodeURIComponent(spreadsheetId)}:batchUpdate`,
        {
          method: "POST",
          body: JSON.stringify({ requests }),
        },
      );
      return jsonResponse({ ...result, rowNumber: rowIndex + 1 });
    }

    if (action === "tardinessEmployeesLookup") {
      if (
        !Array.isArray(body.empCodes) ||
        body.empCodes.length === 0 ||
        body.empCodes.length > maxTardinessImportRows
      ) {
        throw new HttpError(
          400,
          `Look up between 1 and ${maxTardinessImportRows} employee codes.`,
        );
      }
      const empCodes = [...new Set(
        body.empCodes.map((value) => requireEmployeeCode(value)),
      )];
      const lookupSheets = (metadata.sheets || []).filter((item) =>
        ["consolidated", "consolidatedsheet"].includes(
          normalizeHeader(item.properties?.title),
        )
      );
      if (lookupSheets.length !== 1) {
        const employees = await findLeaveMonitoringEmployees(empCodes);
        return jsonResponse({ employees: Object.fromEntries(employees) });
      }
      const lookupSheetName = lookupSheets[0].properties?.title;
      if (!lookupSheetName) {
        throw new HttpError(500, "Could not read the Consolidated sheet name.");
      }
      const result = await googleApi(
        `spreadsheets/${encodeURIComponent(spreadsheetId)}/values/${
          sheetRange(lookupSheetName, "A1:ZZ10000")
        }`,
      );
      const values = Array.isArray(result.values)
        ? result.values as unknown[][]
        : [];
      const employees = findEmployeesInLookupSheet(
        values,
        empCodes,
        "Consolidated",
      );
      const fallbackCodes = empCodes.filter((empCode) => {
        const employee = employees.get(empCode);
        return !employee || !employee.found || employee.missingFields.length > 0;
      });
      if (fallbackCodes.length) {
        const masterlistEmployees = await findLeaveMonitoringEmployees(
          fallbackCodes,
        );
        for (const empCode of fallbackCodes) {
          const employee = masterlistEmployees.get(empCode);
          if (employee?.found) employees.set(empCode, employee);
        }
      }
      return jsonResponse({ employees: Object.fromEntries(employees) });
    }

    if (action === "tardinessEmployeeLookup") {
      const empCode = requireEmployeeCode(body.empCode);
      const dashboardCategory = normalizeHeader(assignment.category);
      const useMasterlistFallback = ["dashboard2", "dashboard3"].includes(
        dashboardCategory,
      );
      const useMikaSheet = [
        "dashboard5",
        "manning",
        "masterlist",
      ].includes(dashboardCategory);
      const lookupSheetLabel = useMikaSheet ? "MIKA" : "Consolidated";
      const lookupSheetAliases = useMikaSheet
        ? ["mika", "mikasheet"]
        : ["consolidated", "consolidatedsheet"];
      const lookupSheets = (metadata.sheets || []).filter((item) =>
        lookupSheetAliases.includes(normalizeHeader(item.properties?.title))
      );
      if (lookupSheets.length !== 1) {
        if (useMasterlistFallback) {
          return jsonResponse(await findLeaveMonitoringEmployee(empCode));
        }
        throw new HttpError(
          404,
          `Could not uniquely find the "${lookupSheetLabel}" tab in this assigned spreadsheet.`,
        );
      }
      const lookupSheetName = lookupSheets[0].properties?.title;
      if (!lookupSheetName) {
        throw new HttpError(
          500,
          `Could not read the ${lookupSheetLabel} sheet name.`,
        );
      }
      const result = await googleApi(
        `spreadsheets/${encodeURIComponent(spreadsheetId)}/values/${
          sheetRange(lookupSheetName, useMikaSheet ? "A3:B" : "A1:ZZ10000")
        }`,
      );
      const values = Array.isArray(result.values)
        ? result.values as unknown[][]
        : [];
      if (useMikaSheet) {
        const mikaEmployee = findMikaEmployee(values, empCode);
        if (dashboardCategory !== "dashboard5" || !mikaEmployee.found) {
          return jsonResponse(mikaEmployee);
        }
        const masterlistEmployee = await findLeaveMonitoringEmployee(
          empCode,
          true,
        );
        const employee = {
          fullname: mikaEmployee.employee.fullname,
          sectionbldg: masterlistEmployee.found
            ? masterlistEmployee.employee.sectionbldg
            : "",
          position: masterlistEmployee.found
            ? masterlistEmployee.employee.position
            : "",
        };
        const missingFields = [
          ...(!employee.fullname ? ["FULLNAME"] : []),
          ...(!employee.sectionbldg ? ["AREA"] : []),
          ...(!employee.position ? ["POSITION"] : []),
        ];
        return jsonResponse({ found: true, employee, missingFields });
      }
      const employee = findEmployeeInLookupSheet(
        values,
        empCode,
        lookupSheetLabel,
      );
      if (useMasterlistFallback && (!employee.found || employee.missingFields.length)) {
        const masterlistEmployee = await findLeaveMonitoringEmployee(empCode);
        if (masterlistEmployee.found) return jsonResponse(masterlistEmployee);
      }
      return jsonResponse(employee);
    }

    if (action === "attendanceCellUpdate") {
      let columnIndex = body.columnIndex;
      let value = body.value;
      const normalizedSheetName = normalizeHeader(sheetName);
      const isAttendanceRelieverSheet =
        normalizedSheetName === "attendancereliever";
      const isAttendanceCrossTrainingSheet =
        normalizedSheetName === "attendancecrosstraining";
      const isAttendanceManningSheet = ["manning", "manningsheet"].includes(
        normalizedSheetName,
      );
      const isGroupedAttendanceSheet = isAttendanceRelieverSheet ||
        isAttendanceCrossTrainingSheet || isAttendanceManningSheet;
      const attendanceFields = isAttendanceManningSheet
        ? attendanceManningFields
        : isAttendanceRelieverSheet
        ? attendanceRelieverFields
        : attendanceCrossTrainingFields;
      const attendanceLegacyFields = isAttendanceRelieverSheet
        ? attendanceRelieverLegacyFields
        : attendanceCrossTrainingLegacyFields;
      const attendanceFieldLayouts = isAttendanceManningSheet
        ? [
          attendanceManningFields,
          attendanceManningShiftOnlyFields,
          attendanceManningStatusOnlyFields,
        ]
        : isGroupedAttendanceSheet
        ? [attendanceFields, attendanceLegacyFields]
        : [attendanceFields];
      const attendanceDateColumnStartIndex =
        isGroupedAttendanceSheet ? 22 : 23;
      const sheetColumnCount = sheet.gridProperties?.columnCount;
      const attendanceColumnMaxIndex = isGroupedAttendanceSheet &&
          typeof sheetColumnCount === "number"
        ? Math.max(
          attendanceMaxColumnIndex,
          Math.min(sheetColumnCount - 1, googleSheetsMaxColumnIndex),
        )
        : attendanceMaxColumnIndex;
      const rowCount = sheet.gridProperties?.rowCount;
      if (
        typeof rowCount !== "number" || rowCount < 1
      ) {
        throw new HttpError(500, "Could not determine the attendance sheet row count.");
      }
      if (
        typeof columnIndex !== "number" || !Number.isInteger(columnIndex) ||
        columnIndex < 0 || columnIndex > attendanceColumnMaxIndex
      ) {
        throw new HttpError(400, "Choose a valid attendance column.");
      }

      const empCode = requireEmployeeCode(body.empCode);
      const attendanceDate = typeof body.attendanceDate === "string"
        ? body.attendanceDate
        : "";
      const requestedRowNumber = body.rowNumber;
      const requestedEmpCodeColumnIndex = body.empCodeColumnIndex;
      const rowNumberHint = typeof requestedRowNumber === "number" &&
          Number.isInteger(requestedRowNumber)
        ? requestedRowNumber
        : null;
      const empCodeColumnIndexHint =
        typeof requestedEmpCodeColumnIndex === "number" &&
            Number.isInteger(requestedEmpCodeColumnIndex)
          ? requestedEmpCodeColumnIndex
          : null;
      if (
        (requestedRowNumber !== undefined ||
          requestedEmpCodeColumnIndex !== undefined) &&
        (rowNumberHint === null ||
          empCodeColumnIndexHint === null ||
          rowNumberHint < 1 ||
          rowNumberHint > Math.min(rowCount, 10_000) ||
          empCodeColumnIndexHint < 0 ||
          empCodeColumnIndexHint > attendanceColumnMaxIndex)
      ) {
        throw new HttpError(400, "Refresh Attendance and choose the employee again.");
      }
      const attendanceBatchRange = (range: string) =>
        `'${sheetName.replace(/'/g, "''")}'!${range}`;
      const attendanceHeaderRange = attendanceBatchRange(
        `A1:${spreadsheetColumnName(attendanceColumnMaxIndex)}50`,
      );
      const attendanceReadQuery = new URLSearchParams({
        majorDimension: "ROWS",
      });
      attendanceReadQuery.append("ranges", attendanceHeaderRange);
      if (rowNumberHint !== null && empCodeColumnIndexHint !== null) {
        const empCodeColumn = spreadsheetColumnName(
          empCodeColumnIndexHint,
        );
        attendanceReadQuery.append(
          "ranges",
          attendanceBatchRange(
            `${empCodeColumn}1:${empCodeColumn}${Math.min(rowCount, 10_000)}`,
          ),
        );
      }
      const headerResult = await googleApi(
        `spreadsheets/${encodeURIComponent(spreadsheetId)}/values:batchGet?${attendanceReadQuery}`,
      );
      const attendanceValueRanges = Array.isArray(headerResult.valueRanges)
        ? headerResult.valueRanges as Array<{ values?: unknown[][] }>
        : [];
      const headerValues = attendanceValueRanges[0]?.values || [];
      const hintedEmployeeCodeRows = attendanceValueRanges[1]?.values || [];
      const attendanceHeader = findAttendanceHeader(headerValues);
      if (
        empCodeColumnIndexHint !== null &&
        empCodeColumnIndexHint !== attendanceHeader.empCodeColumnIndex
      ) {
        throw new HttpError(
          409,
          "The employee code column changed. Refresh Attendance and try again.",
        );
      }
      const headerRow = headerValues[attendanceHeader.rowNumber - 1] || [];
      const shiftColumnIndexes = headerRow
        .map((header, index) =>
          normalizeHeader(header) === "shift" ? index : -1
        )
        .filter((index) => index >= 0);
      const isShiftColumn = shiftColumnIndexes.length === 1 &&
        shiftColumnIndexes[0] === columnIndex;
      const attendanceField = typeof body.field === "string"
        ? normalizeHeader(body.field)
        : isShiftColumn
        ? "shift"
        : "astat";
      let attendanceFieldLayout = attendanceFields;
      let fieldConfig = attendanceFieldLayout.find(({ field }) =>
        field === attendanceField
      );
      const subheaderRow = headerValues[attendanceHeader.rowNumber] || [];
      const requestedDateSerial = attendanceDate
        ? masterlistDateSerial(attendanceDate)
        : null;
      if (
        isGroupedAttendanceSheet &&
        requestedDateSerial !== null
      ) {
        let matchedDateFieldLayout = false;
        for (const fieldLayout of attendanceFieldLayouts) {
          const layoutFieldConfig = fieldLayout.find(({ field }) =>
            field === attendanceField
          );
          if (!layoutFieldConfig) continue;
          for (
            let dateStartIndex = attendanceDateColumnStartIndex;
            dateStartIndex <= Math.min(
              attendanceColumnMaxIndex - fieldLayout.length + 1,
              headerRow.length - 1,
              subheaderRow.length - fieldLayout.length,
            );
            dateStartIndex += 1
          ) {
            if (
              attendanceHeaderDateSerial(headerRow[dateStartIndex]) ===
                requestedDateSerial &&
              normalizeHeader(subheaderRow[
                dateStartIndex + layoutFieldConfig.offset
              ]) === normalizeHeader(layoutFieldConfig.label)
            ) {
              attendanceFieldLayout = fieldLayout;
              fieldConfig = layoutFieldConfig;
              columnIndex = dateStartIndex + layoutFieldConfig.offset;
              matchedDateFieldLayout = true;
              break;
            }
          }
          if (matchedDateFieldLayout) break;
        }
      }
      const groupStartColumnIndex = fieldConfig
        ? columnIndex - fieldConfig.offset
        : -1;
      const hasDateHeader = groupStartColumnIndex >=
        (isGroupedAttendanceSheet ? attendanceDateColumnStartIndex : 5) &&
        groupStartColumnIndex + attendanceFieldLayout.length - 1 <=
          attendanceColumnMaxIndex &&
        hasDateValue(headerRow[groupStartColumnIndex]);
      const hasMatchingSubheader = Boolean(fieldConfig) &&
        normalizeHeader(subheaderRow[columnIndex]) ===
          normalizeHeader(fieldConfig?.label);
      const isStructuredDateColumn = hasDateHeader && hasMatchingSubheader;
      const hasStructuredHeaderTemplate =
        isGroupedAttendanceSheet &&
        attendanceFieldLayouts.some((fieldLayout) =>
          headerRow.some((header, index) =>
            index >= attendanceDateColumnStartIndex &&
            index + fieldLayout.length - 1 <= attendanceColumnMaxIndex &&
            hasDateValue(header) &&
            fieldLayout.every(({ label, offset }) =>
              normalizeHeader(subheaderRow[index + offset]) ===
                normalizeHeader(label)
            )
          )
        );
      let hasAttendanceSubheaderRow = hasStructuredHeaderTemplate;
      if (
        !hasAttendanceSubheaderRow &&
        isGroupedAttendanceSheet
      ) {
        for (const fieldLayout of attendanceFieldLayouts) {
          for (
            let index = attendanceDateColumnStartIndex;
            index <= Math.min(
              attendanceColumnMaxIndex - fieldLayout.length + 1,
              subheaderRow.length - fieldLayout.length,
            );
            index += 1
          ) {
            if (
              fieldLayout.every(({ label, offset }) =>
                normalizeHeader(subheaderRow[index + offset]) ===
                  normalizeHeader(label)
              )
            ) {
              hasAttendanceSubheaderRow = true;
              break;
            }
          }
          if (hasAttendanceSubheaderRow) break;
        }
      }
      const isLegacyDateColumn = attendanceField === "astat" &&
        columnIndex >=
          (isGroupedAttendanceSheet ? attendanceDateColumnStartIndex : 5) &&
        columnIndex <= attendanceColumnMaxIndex &&
        hasDateValue(headerRow[columnIndex]);
      const isDateColumn = Boolean(fieldConfig) &&
        (isStructuredDateColumn || isLegacyDateColumn);
      const firstEmployeeRowNumber = attendanceHeader.rowNumber +
        (hasAttendanceSubheaderRow ? 2 : 1);
      const createDateHeader = !isShiftColumn && !isDateColumn &&
        Boolean(fieldConfig) &&
        groupStartColumnIndex >= attendanceDateColumnStartIndex &&
        groupStartColumnIndex + attendanceFieldLayout.length - 1 <=
          attendanceColumnMaxIndex &&
        !hasCellData(headerRow[groupStartColumnIndex]) &&
        Boolean(attendanceDate) &&
        isGroupedAttendanceSheet;
      const insertSubheaderRow = createDateHeader &&
        !hasAttendanceSubheaderRow;
      const isValidShiftColumn = attendanceField === "shift" &&
        (isShiftColumn || isDateColumn);
      const isValidDateField = attendanceField !== "shift" && isDateColumn;
      if (!isValidShiftColumn && !isValidDateField && !createDateHeader) {
        throw new HttpError(
          400,
          "Only SHIFT and the date fields defined on this attendance sheet can be edited.",
        );
      }
      if (isDateColumn) {
        if (requestedDateSerial === null) {
          throw new HttpError(400, "A date is required for this attendance column.");
        }
        if (
          attendanceHeaderDateSerial(
            headerRow[isStructuredDateColumn
              ? groupStartColumnIndex
              : columnIndex],
          ) !==
            requestedDateSerial
        ) {
          throw new HttpError(
            409,
            "The selected date does not match this column. Refresh the table and try again.",
          );
        }
      }
      const attendanceDropdownOptions = await getDashboardDropdownOptions(
        normalizeHeader(assignment.category),
        spreadsheetId,
      );
      const allowedCellValues = attendanceField === "shift"
        ? getActiveDropdownValues(
          "shift",
          ["AM", "PM"],
          attendanceDropdownOptions,
        )
        : attendanceField === "astat"
        ? getActiveDropdownValues(
          "attendancecategory",
          attendanceCellCategories,
          attendanceDropdownOptions,
        )
        : [];
      if (typeof value === "string") {
        value = value.toUpperCase();
      }
      if (
        typeof value !== "string" ||
        value.length > 5000 ||
        (["shift", "astat"].includes(attendanceField) &&
          value !== "" && !allowedCellValues.includes(value))
      ) {
        throw new HttpError(
          400,
          attendanceField === "shift"
            ? "Choose AM or PM for SHIFT."
            : attendanceField === "astat"
            ? "Choose a category from the attendance list."
            : "Enter a value no longer than 5,000 characters.",
        );
      }
      if (createDateHeader && !value) {
        throw new HttpError(
          400,
          "Enter a value before creating a new date group.",
        );
      }
      const newDateSerial = createDateHeader
        ? requestedDateSerial ?? masterlistDateSerial(attendanceDate)
        : 0;

      const lastRowNumber = Math.min(rowCount, 10000);
      if (firstEmployeeRowNumber > lastRowNumber) {
        throw new HttpError(404, "No employee rows were found in this attendance sheet.");
      }
      if (
        rowNumberHint !== null &&
        (rowNumberHint < firstEmployeeRowNumber ||
          rowNumberHint > lastRowNumber)
      ) {
        throw new HttpError(
          409,
          "The employee row changed. Refresh Attendance and try again.",
        );
      }
      if (createDateHeader) {
        if (rowCount > 10000 || (insertSubheaderRow && rowCount >= 10000)) {
          throw new HttpError(
            400,
            "Cannot safely add a date column to a sheet with more than 10,000 rows.",
          );
        }
        const columnCount = sheet.gridProperties?.columnCount;
        if (
          typeof sheet.sheetId !== "number" ||
          typeof columnCount !== "number"
        ) {
          throw new HttpError(
            500,
            "Could not determine the attendance sheet dimensions.",
          );
        }
        const groupEndColumnIndex = groupStartColumnIndex +
          attendanceFieldLayout.length - 1;
        if (
          headerRow.slice(groupStartColumnIndex, groupEndColumnIndex + 1)
            .some(hasCellData)
        ) {
          throw new HttpError(
            409,
            "Cannot create this date group because its header columns already contain data.",
          );
        }
        const conflictingSubheader = attendanceFieldLayout.some(
          ({ label, offset }) => {
            const existing = subheaderRow[groupStartColumnIndex + offset];
            return hasCellData(existing) &&
              normalizeHeader(existing) !== normalizeHeader(label);
          },
        );
        if (conflictingSubheader) {
          throw new HttpError(
            409,
            "Cannot create this date group because its subheader columns are in use.",
          );
        }
        const firstDataRowNumber = firstEmployeeRowNumber;
        const lastExistingColumnIndex = Math.min(
          groupEndColumnIndex,
          columnCount - 1,
        );
        if (
          groupStartColumnIndex < columnCount &&
          firstDataRowNumber <= lastRowNumber
        ) {
          const targetStartColumn = spreadsheetColumnName(
            groupStartColumnIndex,
          );
          const targetEndColumn = spreadsheetColumnName(
            lastExistingColumnIndex,
          );
          const targetColumnResult = await googleApi(
            `spreadsheets/${encodeURIComponent(spreadsheetId)}/values/${
              sheetRange(
                sheetName,
                `${targetStartColumn}${firstDataRowNumber}:${targetEndColumn}${lastRowNumber}`,
              )
            }?valueRenderOption=FORMULA`,
          );
          const targetColumnValues = Array.isArray(targetColumnResult.values)
            ? targetColumnResult.values as unknown[][]
            : [];
          if (
            targetColumnValues.some((row) =>
              Array.isArray(row) && row.some(hasCellData)
            )
          ) {
            throw new HttpError(
              409,
              "Cannot create this date group because its employee cells already contain data.",
            );
          }
        }
      }
      const normalizedEmpCode = empCode.toUpperCase();
      let employeeRowNumber: number;
      if (
        rowNumberHint !== null &&
        empCodeColumnIndexHint !== null
      ) {
        const matchingRowNumbers = hintedEmployeeCodeRows.flatMap(
          (row, index) => {
            const matchedRowNumber = index + 1;
            const code = String(row[0] ?? "").trim().toUpperCase();
            return matchedRowNumber >= firstEmployeeRowNumber &&
                matchedRowNumber <= lastRowNumber &&
                code === normalizedEmpCode
              ? [matchedRowNumber]
              : [];
          },
        );
        if (!matchingRowNumbers.length) {
          throw new HttpError(
            404,
            `No employee was found with EMPCODE "${empCode}".`,
          );
        }
        if (matchingRowNumbers.length > 1) {
          throw new HttpError(
            409,
            `EMPCODE "${empCode}" is not unique. Correct the duplicate codes before editing.`,
          );
        }
        if (matchingRowNumbers[0] !== rowNumberHint) {
          throw new HttpError(
            409,
            "The employee row changed. Refresh Attendance and try again.",
          );
        }
        employeeRowNumber = matchingRowNumbers[0];
      } else {
        const empCodeColumn = spreadsheetColumnName(
          attendanceHeader.empCodeColumnIndex,
        );
        const employeeCodesResult = await googleApi(
          `spreadsheets/${encodeURIComponent(spreadsheetId)}/values/${
            sheetRange(
              sheetName,
              `${empCodeColumn}${firstEmployeeRowNumber}:${empCodeColumn}${lastRowNumber}`,
            )
          }`,
        );
        const employeeCodeRows = Array.isArray(employeeCodesResult.values)
          ? employeeCodesResult.values as unknown[][]
          : [];
        const matchingRowNumbers = employeeCodeRows.flatMap((row, index) => {
          const code = String(Array.isArray(row) ? row[0] ?? "" : "")
            .trim()
            .toUpperCase();
          return code === normalizedEmpCode
            ? [firstEmployeeRowNumber + index]
            : [];
        });
        if (!matchingRowNumbers.length) {
          throw new HttpError(404, `No employee was found with EMPCODE "${empCode}".`);
        }
        if (matchingRowNumbers.length > 1) {
          throw new HttpError(
            409,
            `EMPCODE "${empCode}" is not unique. Correct the duplicate codes before editing.`,
          );
        }
        employeeRowNumber = matchingRowNumbers[0];
      }
      const rowNumber = employeeRowNumber + (insertSubheaderRow ? 1 : 0);
      const cellData = value
        ? { userEnteredValue: { stringValue: value } }
        : {};
      const requests: Record<string, unknown>[] = [];
      if (createDateHeader) {
        const columnCount = sheet.gridProperties?.columnCount;
        if (
          typeof sheet.sheetId !== "number" ||
          typeof columnCount !== "number"
        ) {
          throw new HttpError(
            500,
            "Could not determine the attendance sheet dimensions.",
          );
        }
        if (insertSubheaderRow) {
          requests.push({
            insertDimension: {
              range: {
                sheetId: sheet.sheetId,
                dimension: "ROWS",
                startIndex: attendanceHeader.rowNumber,
                endIndex: attendanceHeader.rowNumber + 1,
              },
              inheritFromBefore: true,
            },
          });
        }
        const groupEndColumnIndex = groupStartColumnIndex +
          attendanceFieldLayout.length - 1;
        if (columnCount < groupEndColumnIndex + 1) {
          requests.push({
            appendDimension: {
              sheetId: sheet.sheetId,
              dimension: "COLUMNS",
              length: groupEndColumnIndex + 1 - columnCount,
            },
          });
        }
        requests.push({
          updateCells: {
            range: {
              sheetId: sheet.sheetId,
              startRowIndex: attendanceHeader.rowNumber - 1,
              endRowIndex: attendanceHeader.rowNumber,
              startColumnIndex: groupStartColumnIndex,
              endColumnIndex: groupEndColumnIndex + 1,
            },
            rows: [{
              values: [
                {
                  userEnteredValue: { numberValue: newDateSerial },
                  userEnteredFormat: {
                    numberFormat: {
                      type: "DATE",
                      pattern: dashboardDateNumberFormat,
                    },
                  },
                },
                {},
                {},
              ],
            }],
            fields: "userEnteredValue,userEnteredFormat.numberFormat",
          },
        });
        requests.push({
          updateCells: {
            range: {
              sheetId: sheet.sheetId,
              startRowIndex: attendanceHeader.rowNumber,
              endRowIndex: attendanceHeader.rowNumber + 1,
              startColumnIndex: groupStartColumnIndex,
              endColumnIndex: groupEndColumnIndex + 1,
            },
            rows: [{
              values: attendanceFieldLayout.map(({ label }) => ({
                userEnteredValue: { stringValue: label },
              })),
            }],
            fields: "userEnteredValue",
          },
        });
      }
      requests.push({
        updateCells: {
          range: {
            sheetId: sheet.sheetId,
            startRowIndex: rowNumber - 1,
            endRowIndex: rowNumber,
            startColumnIndex: columnIndex,
            endColumnIndex: columnIndex + 1,
          },
          rows: [{ values: [cellData] }],
          fields: "userEnteredValue",
        },
      });
      await updateAttendanceSheetCopies(
        spreadsheetId,
        assignment.spreadsheet_name,
        sheetName,
        sheet.sheetId,
        requests,
      );
      if (createDateHeader) {
        dashboardSpreadsheetMetadataCache.delete(spreadsheetId);
      }
      return jsonResponse({
        updated: true,
        rowNumber,
        createdDateHeader: createDateHeader,
        dateStartColumnIndex: createDateHeader
          ? groupStartColumnIndex
          : undefined,
      });
    }

    if (action === "tardinessRowUpdate") {
      const dashboardDropdownOptions = await getDashboardDropdownOptions(
        normalizeHeader(assignment.category),
        spreadsheetId,
      );
      const changes = parseChanges(
        body.changes,
        tardinessEditableFields,
        dashboardDropdownOptions.options,
        dashboardDropdownOptions.hiddenOptions,
      );
      const valuesResult = await googleApi(
        `spreadsheets/${encodeURIComponent(spreadsheetId)}/values/${
          sheetRange(sheetName, "A1:Z10000")
        }`,
      );
      const values = Array.isArray(valuesResult.values)
        ? valuesResult.values as unknown[][]
        : [];
      const tardinessTable = findTardinessHeader(values);
      const empCode = requireEmployeeCode(body.empCode);
      const rowIndex = findUniqueRecordRowIndex(
        values,
        tardinessTable.headerRowNumber - 1,
        tardinessTable.columnIndexes.empcode,
        empCode,
        parseRecordSnapshot(body.recordSnapshot),
        "monitoring row",
      );
      const targetRow = values[rowIndex] || [];
      const changesByField = new Map(
        changes.map(({ field, value }) => [field, value]),
      );
      const label = changesByField.get("label") ??
        String(targetRow[tardinessTable.columnIndexes.label] ?? "").toUpperCase();
      const lateRange = getTardinessLateRange(label);
      if (
        changes.length === 0 &&
        String(targetRow[tardinessTable.columnIndexes.laterange] ?? "")
          .trim().toUpperCase() === lateRange
      ) {
        return jsonResponse({ unchanged: true, lateRange });
      }
      const updates = [
        ...changes,
        { field: "laterange", value: lateRange },
      ];
      const requests = updates.map(({ field, value }) => ({
        updateCells: {
          range: {
            sheetId: sheet.sheetId,
            startRowIndex: rowIndex,
            endRowIndex: rowIndex + 1,
            startColumnIndex: tardinessTable.columnIndexes[field],
            endColumnIndex: tardinessTable.columnIndexes[field] + 1,
          },
          rows: [{
            values: [value
              ? { userEnteredValue: { stringValue: value } }
              : {}],
          }],
          fields: "userEnteredValue",
        },
      }));
      await googleApi(
        `spreadsheets/${encodeURIComponent(spreadsheetId)}:batchUpdate`,
        {
          method: "POST",
          body: JSON.stringify({ requests }),
        },
      );
      return jsonResponse({ updated: true, rowNumber: rowIndex + 1, lateRange });
    }

    if (action === "idrRowUpdate") {
      if (normalizeHeader(sheetName) !== "idr") {
        throw new HttpError(
          403,
          "IDR records can only be updated in the IDR sheet.",
        );
      }
      const emploc = typeof body.emploc === "string"
        ? body.emploc.trim().toUpperCase()
        : "";
      if (!emploc || emploc.length > 100) {
        throw new HttpError(400, "Enter a valid EMPLOC for this IDR record.");
      }
      const changes = parseChanges(body.changes, idrEditableFields);
      changes.forEach(({ field, value }) => {
        if (value && !idrEditableValues[field]?.has(value)) {
          throw new HttpError(400, `Choose a valid ${field.toUpperCase()} value.`);
        }
      });
      const valuesResult = await googleApi(
        `spreadsheets/${encodeURIComponent(spreadsheetId)}/values/${
          sheetRange(sheetName, "A1:Z10000")
        }`,
      );
      const values = Array.isArray(valuesResult.values)
        ? valuesResult.values as unknown[][]
        : [];
      const idrTable = findIdrHeader(values);
      const rowIndex = findUniqueRecordRowIndex(
        values,
        idrTable.headerRowNumber - 1,
        idrTable.columnIndexes.emploc,
        emploc,
        parseRecordSnapshot(body.recordSnapshot),
        "IDR record",
      );
      if (!changes.length) return jsonResponse({ unchanged: true });

      const requests = changes.map(({ field, value }) => {
        const columnIndex = idrTable.columnIndexes[field];
        return {
          updateCells: {
            range: {
              sheetId: sheet.sheetId,
              startRowIndex: rowIndex,
              endRowIndex: rowIndex + 1,
              startColumnIndex: columnIndex,
              endColumnIndex: columnIndex + 1,
            },
            rows: [{
              values: [value
                ? { userEnteredValue: { stringValue: value } }
                : {}],
            }],
            fields: "userEnteredValue",
          },
        };
      });
      await googleApi(
        `spreadsheets/${encodeURIComponent(spreadsheetId)}:batchUpdate`,
        {
          method: "POST",
          body: JSON.stringify({ requests }),
        },
      );
      return jsonResponse({ updated: true, rowNumber: rowIndex + 1 });
    }

    if (action === "idrRowAppend") {
      if (normalizeHeader(sheetName) !== "idr") {
        throw new HttpError(
          403,
          "IDR entries can only be added to the IDR sheet.",
        );
      }
      const changes = parseChanges(body.changes, idrEntryFields);
      const changesByField = new Map(
        changes.map(({ field, value }) => [field, value]),
      );
      const missingFields = [
        ["emploc", "EMPLOC"],
        ["fullname", "FULL NAME"],
        ["area", "AREA"],
        ["position", "POSITION"],
        ["offensedate", "OFFENSE/INCIDENT DATE"],
        ["noofinfractioncommitted", "NO. OF INFRACTION COMMITTED"],
        ["articleviolation", "ARTICLE VIOLATION"],
        ["infractions", "INFRACTIONS"],
        ["casedetail", "CASE DETAIL"],
        ["casesubdetail", "CASE SUB DETAIL"],
        ["disciplinaryaction", "DISCIPLINARY ACTION"],
        ["datenoticeexplainissued", "DATE NOTICE TO EXPLAIN (NTE) ISSUED"],
        ["dateofnoticedecision", "DATE OF NOTICE OF DECISION"],
        [
          "sectionheadapproveddateofsuspension",
          "SECTION HEAD APPROVED DATE OF SUSPENSION",
        ],
        ["status", "STATUS"],
        ["remarks", "REMARKS"],
      ]
        .filter(([field]) => !changesByField.get(field)?.trim())
        .map(([, label]) => label);
      if (missingFields.length) {
        throw new HttpError(
          400,
          `Complete the required fields: ${missingFields.join(", ")}.`,
        );
      }

      const dateFields = [
        "offensedate",
        "datenoticeexplainissued",
        "dateofnoticedecision",
        "sectionheadapproveddateofsuspension",
      ];
      const dateSerials = new Map<string, number>();
      dateFields.forEach((field) => {
        const value = changesByField.get(field) || "";
        if (value) {
          dateSerials.set(
            field,
            googleDateSerial(value, `Enter a valid ${field} date.`),
          );
        }
      });
      const valuesResult = await googleApi(
        `spreadsheets/${encodeURIComponent(spreadsheetId)}/values/${
          sheetRange(sheetName, "A1:ZZ10000")
        }`,
      );
      const values = Array.isArray(valuesResult.values)
        ? valuesResult.values as unknown[][]
        : [];
      const idrTable = findIdrHeader(values);
      if (idrTable.headerRowNumber > 8) {
        throw new HttpError(
          400,
          "The IDR header must be within rows 1–8 so new entries can begin at row 10.",
        );
      }
      const rowIndex = Math.max(values.length, idrTable.headerRowNumber + 1, 9);
      if (rowIndex >= 10000) {
        throw new HttpError(
          400,
          "The IDR sheet has reached the 10,000-row entry limit.",
        );
      }
      const rowCount = sheet.gridProperties?.rowCount;
      if (typeof rowCount !== "number" || rowCount < 1) {
        throw new HttpError(500, "Could not determine the IDR sheet row count.");
      }
      const offenseDate = changesByField.get("offensedate") || "";
      const month = tardinessMonthNames[Number(offenseDate.slice(5, 7)) - 1];
      const updates = [
        ...changes.filter(({ field }) => field !== "month"),
        { field: "month", value: month },
      ];
      const requests: Record<string, unknown>[] = [];
      if (rowIndex >= rowCount) {
        requests.push({
          appendDimension: {
            sheetId: sheet.sheetId,
            dimension: "ROWS",
            length: rowIndex - rowCount + 1,
          },
        });
      }
      for (const { field, value } of updates) {
        const isDateField = dateFields.includes(field);
        const dateSerial = dateSerials.get(field);
        const cellData = isDateField && dateSerial !== undefined
          ? {
            userEnteredValue: { numberValue: dateSerial },
            userEnteredFormat: {
              numberFormat: {
                type: "DATE",
                pattern: dashboardDateNumberFormat,
              },
            },
          }
          : value
          ? { userEnteredValue: { stringValue: value } }
          : {};
        requests.push({
          updateCells: {
            range: {
              sheetId: sheet.sheetId,
              startRowIndex: rowIndex,
              endRowIndex: rowIndex + 1,
              startColumnIndex: idrTable.columnIndexes[field],
              endColumnIndex: idrTable.columnIndexes[field] + 1,
            },
            rows: [{ values: [cellData] }],
            fields: isDateField
              ? "userEnteredValue,userEnteredFormat.numberFormat"
              : "userEnteredValue",
          },
        });
      }
      await googleApi(
        `spreadsheets/${encodeURIComponent(spreadsheetId)}:batchUpdate`,
        {
          method: "POST",
          body: JSON.stringify({ requests }),
        },
      );
      return jsonResponse({ added: true, rowNumber: rowIndex + 1 });
    }

    if (
      action === "tardinessRowsImport" ||
      action === "monitoringRowsImport"
    ) {
      const isAbsentEntry = action === "monitoringRowsImport" &&
        normalizeHeader(assignment.category) === "dashboard3";
      if (
        !Array.isArray(body.entries) ||
        body.entries.length === 0 ||
        body.entries.length > maxTardinessImportRows
      ) {
        throw new HttpError(
          400,
          `Import between 1 and ${maxTardinessImportRows} monitoring entries.`,
        );
      }
      const dashboardDropdownOptions = await getDashboardDropdownOptions(
        normalizeHeader(assignment.category),
        spreadsheetId,
      );
      const entryChanges = body.entries.map((entry, index) => {
        if (!entry || typeof entry !== "object" || Array.isArray(entry)) {
          throw new HttpError(400, `Import entry ${index + 1} is invalid.`);
        }
        try {
          return parseChanges(
            (entry as { changes?: unknown }).changes,
            isAbsentEntry ? absentEntryFields : tardinessEntryFields,
            dashboardDropdownOptions.options,
            dashboardDropdownOptions.hiddenOptions,
          );
        } catch (error) {
          if (error instanceof HttpError) {
            throw new HttpError(
              error.status,
              `Import entry ${index + 1}: ${error.message}`,
            );
          }
          throw error;
        }
      });
      return jsonResponse(
        await appendMonitoringEntries(
          spreadsheetId,
          sheetName,
          sheet,
          entryChanges,
          isAbsentEntry,
        ),
      );
    }

    if (action === "tardinessRowAppend" || action === "absentRowAppend") {
      const isAbsentEntry = action === "absentRowAppend";
      const dashboardDropdownOptions = await getDashboardDropdownOptions(
        normalizeHeader(assignment.category),
        spreadsheetId,
      );
      const changes = parseChanges(
        body.changes,
        isAbsentEntry ? absentEntryFields : tardinessEntryFields,
        dashboardDropdownOptions.options,
        dashboardDropdownOptions.hiddenOptions,
      );
      return jsonResponse(
        await appendMonitoringEntries(
          spreadsheetId,
          sheetName,
          sheet,
          [changes],
          isAbsentEntry,
        ),
      );
    }

    if (
      action === "momCellUpdate" || action === "momAppend" ||
      action === "momAdvance"
    ) {
      const valuesResult = await googleApi(
        `spreadsheets/${encodeURIComponent(spreadsheetId)}/values/${
          sheetRange(sheetName, "A1:Z10000")
        }`,
      );
      const values = Array.isArray(valuesResult.values)
        ? valuesResult.values as unknown[][]
        : [];
      const momTable = getMomTable(values);
      const rowCount = sheet.gridProperties?.rowCount;
      if (typeof rowCount !== "number" || rowCount < 1) {
        throw new HttpError(500, "Could not determine the M.O.M sheet row count.");
      }

      if (action === "momAdvance") {
        const currentMarkers = values.flatMap((row, index) =>
          index + 1 > momTable.headerRowNumber &&
            isMomCurrentMeetingMarkerRow(
              row || [],
              momTable.headerColumnIndexes,
            )
            ? [index + 1]
            : []
        );
        const currentMarkerRowNumber = currentMarkers[currentMarkers.length - 1];
        if (!currentMarkerRowNumber) {
          return jsonResponse({ advanced: false });
        }

        let currentDateWeek = "";
        let lastPopulatedRowNumber = currentMarkerRowNumber;
        values.slice(currentMarkerRowNumber).forEach((row, index) => {
          if (!row?.some((cell) => String(cell ?? "").trim())) return;
          lastPopulatedRowNumber = currentMarkerRowNumber + index + 1;
          if (!currentDateWeek) {
            currentDateWeek = String(
              row[momTable.headerColumnIndexes[0]] ?? "",
            ).trim();
          }
        });
        const currentDate = getMomDateKey(currentDateWeek);
        const today = typeof body.today === "string" ? body.today : "";
        googleDateSerial(
          today,
          "A valid current date is required to advance the M.O.M meeting.",
        );
        if (!currentDate || currentDate >= today) {
          return jsonResponse({ advanced: false });
        }

        const nextMarkerRowNumber = lastPopulatedRowNumber + 1;
        const requests: Record<string, unknown>[] = [];
        if (nextMarkerRowNumber > rowCount) {
          requests.push({
            appendDimension: {
              sheetId: sheet.sheetId,
              dimension: "ROWS",
              length: nextMarkerRowNumber - rowCount,
            },
          });
        }
        const dateWeekColumnIndex = momTable.headerColumnIndexes[0];
        requests.push({
          updateCells: {
            range: {
              sheetId: sheet.sheetId,
              startRowIndex: nextMarkerRowNumber - 1,
              endRowIndex: nextMarkerRowNumber,
              startColumnIndex: dateWeekColumnIndex,
              endColumnIndex: dateWeekColumnIndex + 1,
            },
            rows: [{ values: [{ userEnteredValue: { stringValue: " " } }] }],
            fields: "userEnteredValue",
          },
        });
        await googleApi(
          `spreadsheets/${encodeURIComponent(spreadsheetId)}:batchUpdate`,
          {
            method: "POST",
            body: JSON.stringify({ requests }),
          },
        );
        return jsonResponse({
          advanced: true,
          archivedDate: currentDate,
          currentMeetingStartRowNumber: nextMarkerRowNumber,
        });
      }

      if (action === "momCellUpdate") {
        const dashboardDropdownOptions = await getDashboardDropdownOptions(
          normalizeHeader(assignment.category),
          spreadsheetId,
        );
        const rowNumber = body.rowNumber;
        const columnIndex = body.columnIndex;
        let value = body.value;
        if (
          typeof rowNumber !== "number" || !Number.isInteger(rowNumber) ||
          rowNumber <= momTable.headerRowNumber || rowNumber > values.length
        ) {
          throw new HttpError(400, "Choose a valid M.O.M data row.");
        }
        if (
          typeof columnIndex !== "number" || !Number.isInteger(columnIndex) ||
          !momTable.headerColumnIndexes.includes(columnIndex)
        ) {
          throw new HttpError(400, "Only the six approved M.O.M columns can be edited.");
        }
        if (typeof value !== "string" || value.length > 5000) {
          throw new HttpError(400, "M.O.M cell values must be text up to 5000 characters.");
        }
        const isImplementationDate =
          columnIndex === momTable.headerColumnIndexes[4];
        value = value.toUpperCase();
        if (isImplementationDate && value) {
          googleDateSerial(value, "Enter a valid DATE OF IMPLEMENTATION.");
        }
        const targetRow = values[rowNumber - 1] || [];
        if (isMomHeaderRow(targetRow, momTable.headerColumnIndexes)) {
          throw new HttpError(400, "M.O.M header rows cannot be edited.");
        }
        if (
          !momTable.headerColumnIndexes.some((index) =>
            String(targetRow[index] ?? "").trim()
          )
        ) {
          throw new HttpError(400, "Only existing M.O.M data rows can be edited.");
        }
        if (columnIndex === momTable.headerColumnIndexes[0]) {
          const mergeQuery = new URLSearchParams({
            fields: "sheets(properties(sheetId),merges)",
          });
          const mergeMetadata = await googleApi(
            `spreadsheets/${encodeURIComponent(spreadsheetId)}?${mergeQuery}`,
          ) as SheetMetadata;
          const merges = mergeMetadata.sheets?.find((item) =>
            item.properties?.sheetId === sheet.sheetId
          )?.merges || [];
          const isMergedContinuation = merges.some((range) =>
            range.startRowIndex !== undefined &&
            range.endRowIndex !== undefined &&
            range.startColumnIndex !== undefined &&
            range.endColumnIndex !== undefined &&
            rowNumber - 1 >= range.startRowIndex &&
            rowNumber - 1 < range.endRowIndex &&
            columnIndex >= range.startColumnIndex &&
            columnIndex < range.endColumnIndex &&
            rowNumber - 1 !== range.startRowIndex
          );
          if (isMergedContinuation) {
            throw new HttpError(
              400,
              "Edit DATE/WEEK in the first row of the merged meeting.",
            );
          }
        }
        const statusColumnIndex = momTable.headerColumnIndexes[5];
        if (columnIndex === statusColumnIndex && value) {
          const status = getActiveDropdownValues(
            "statusremarks",
            momStatusOptions,
            dashboardDropdownOptions,
          ).find((option) => option === value);
          if (!status) {
            throw new HttpError(400, "Choose Pending, Ongoing, or Done for STATUS REMARKS.");
          }
          value = status;
        }
        const cellData = isImplementationDate && value
          ? {
            userEnteredValue: {
              numberValue: googleDateSerial(
                value,
                "Enter a valid DATE OF IMPLEMENTATION.",
              ),
            },
            userEnteredFormat: {
              numberFormat: {
                type: "DATE",
                pattern: dashboardDateNumberFormat,
              },
            },
          }
          : { userEnteredValue: { stringValue: value } };
        await googleApi(
          `spreadsheets/${encodeURIComponent(spreadsheetId)}:batchUpdate`,
          {
            method: "POST",
            body: JSON.stringify({
              requests: [{
                updateCells: {
                  range: {
                    sheetId: sheet.sheetId,
                    startRowIndex: rowNumber - 1,
                    endRowIndex: rowNumber,
                    startColumnIndex: columnIndex,
                    endColumnIndex: columnIndex + 1,
                  },
                  rows: [{ values: [cellData] }],
                  fields: isImplementationDate && value
                    ? "userEnteredValue,userEnteredFormat.numberFormat"
                    : "userEnteredValue",
                },
              }],
            }),
          },
        );
        return jsonResponse({ updated: true, rowNumber, columnIndex });
      }

      const dashboardDropdownOptions = await getDashboardDropdownOptions(
        normalizeHeader(assignment.category),
        spreadsheetId,
      );
      const rows = parseMomRows(
        body.rows,
        dashboardDropdownOptions.options.statusremarks || [],
        dashboardDropdownOptions.hiddenOptions.statusremarks || [],
      );
      const currentMarkers = values.flatMap((row, index) =>
        index + 1 > momTable.headerRowNumber &&
          isMomCurrentMeetingMarkerRow(
            row || [],
            momTable.headerColumnIndexes,
          )
          ? [index + 1]
          : []
      );
      const currentMarkerRowNumber = currentMarkers[currentMarkers.length - 1];
      const hasCurrentMarker = Boolean(currentMarkerRowNumber);
      if (!hasCurrentMarker && !rows[0].dateWeek.trim()) {
        throw new HttpError(400, "Enter DATE/WEEK in the first row before creating a current meeting.");
      }

      const markerRowNumber = currentMarkerRowNumber ?? values.length + 1;
      const firstDataRowNumber = hasCurrentMarker
        ? values.length + 1
        : markerRowNumber + 1;
      const existingCurrentRows = hasCurrentMarker
        ? values.slice(markerRowNumber)
        : [];
      const hasExistingCurrentRows = existingCurrentRows.some((row) =>
        row?.some((cell) => String(cell ?? "").trim())
      );
      const currentDateWeek = existingCurrentRows.map((row) =>
        String(row[momTable.headerColumnIndexes[0]] ?? "").trim()
      ).find(Boolean) || rows[0].dateWeek;
      if (!currentDateWeek.trim()) {
        throw new HttpError(400, "Enter DATE/WEEK in the first row before saving the current meeting.");
      }
      if (hasCurrentMarker) {
        const hasDifferentDateWeek = existingCurrentRows.some((row) => {
          const dateWeek = String(row[momTable.headerColumnIndexes[0]] ?? "")
            .trim();
          return dateWeek &&
            dateWeek.toUpperCase() !== currentDateWeek.trim().toUpperCase();
        });
        if (hasDifferentDateWeek) {
          throw new HttpError(
            409,
            "The current meeting contains more than one DATE/WEEK value and cannot be merged.",
          );
        }
      }
      if (
        rows.some(({ dateWeek }) =>
          dateWeek.trim() &&
          dateWeek.trim().toUpperCase() !== currentDateWeek.trim().toUpperCase()
        )
      ) {
        throw new HttpError(
          400,
          "All rows in a current meeting must use the same DATE/WEEK value.",
        );
      }
      const requiredEndRow = firstDataRowNumber + rows.length - 1;
      const requests: Record<string, unknown>[] = [];
      if (requiredEndRow > rowCount) {
        requests.push({
          appendDimension: {
            sheetId: sheet.sheetId,
            dimension: "ROWS",
            length: requiredEndRow - rowCount,
          },
        });
      }
      if (!hasCurrentMarker) {
        const dateWeekColumnIndex = momTable.headerColumnIndexes[0];
        requests.push({
          updateCells: {
            range: {
              sheetId: sheet.sheetId,
              startRowIndex: markerRowNumber - 1,
              endRowIndex: markerRowNumber,
              startColumnIndex: dateWeekColumnIndex,
              endColumnIndex: dateWeekColumnIndex + 1,
            },
            rows: [{ values: [{ userEnteredValue: { stringValue: " " } }] }],
            fields: "userEnteredValue",
          },
        });
      }
      rows.forEach((row, rowIndex) => {
        const rowNumber = firstDataRowNumber + rowIndex;
        const valuesForRow = momRowFields.map((field, fieldIndex) => ({
          fieldIndex,
          columnIndex: momTable.headerColumnIndexes[fieldIndex],
          value: row[field as keyof MomRow],
        }));
        valuesForRow.forEach(({ fieldIndex, columnIndex, value }) => {
          if (
            columnIndex === momTable.headerColumnIndexes[0] &&
            (hasExistingCurrentRows || rowIndex > 0)
          ) return;
          const isImplementationDate = fieldIndex === 4 && Boolean(value);
          const cellData = isImplementationDate
            ? {
              userEnteredValue: {
                numberValue: googleDateSerial(
                  value,
                  "Enter a valid DATE OF IMPLEMENTATION.",
                ),
              },
              userEnteredFormat: {
                numberFormat: {
                  type: "DATE",
                  pattern: dashboardDateNumberFormat,
                },
              },
            }
            : { userEnteredValue: { stringValue: value } };
          requests.push({
            updateCells: {
              range: {
                sheetId: sheet.sheetId,
                startRowIndex: rowNumber - 1,
                endRowIndex: rowNumber,
                startColumnIndex: columnIndex,
                endColumnIndex: columnIndex + 1,
              },
              rows: [{ values: [cellData] }],
              fields: isImplementationDate
                ? "userEnteredValue,userEnteredFormat.numberFormat"
                : "userEnteredValue",
            },
          });
        });
      });
      const firstCurrentRowNumber = markerRowNumber + 1;
      const currentRowsEndIndex = requiredEndRow;
      const mergeStartRowIndex = firstCurrentRowNumber - 1;
      if (currentRowsEndIndex - mergeStartRowIndex > 1) {
        const mergeQuery = new URLSearchParams({
          fields: "sheets(properties(sheetId),merges)",
        });
        const mergeMetadata = await googleApi(
          `spreadsheets/${encodeURIComponent(spreadsheetId)}?${mergeQuery}`,
        ) as SheetMetadata;
        const merges = mergeMetadata.sheets?.find((item) =>
          item.properties?.sheetId === sheet.sheetId
        )?.merges || [];
        const dateWeekColumnIndex = momTable.headerColumnIndexes[0];
        const existingCurrentMerges = merges.filter((range) =>
          range.startRowIndex !== undefined &&
          range.endRowIndex !== undefined &&
          range.startColumnIndex !== undefined &&
          range.endColumnIndex !== undefined &&
          range.startRowIndex < currentRowsEndIndex &&
          range.endRowIndex > mergeStartRowIndex &&
          range.startColumnIndex <= dateWeekColumnIndex &&
          range.endColumnIndex > dateWeekColumnIndex
        );
        existingCurrentMerges.forEach((range) => {
          if (
            range.startColumnIndex !== dateWeekColumnIndex ||
            range.endColumnIndex !== dateWeekColumnIndex + 1 ||
            range.startRowIndex! < mergeStartRowIndex
          ) {
            throw new HttpError(
              409,
              "The current DATE/WEEK cells overlap a merge outside the current meeting.",
            );
          }
          requests.push({
            unmergeCells: {
              range: {
                sheetId: sheet.sheetId,
                startRowIndex: range.startRowIndex,
                endRowIndex: range.endRowIndex,
                startColumnIndex: range.startColumnIndex,
                endColumnIndex: range.endColumnIndex,
              },
            },
          });
        });
        requests.push({
          mergeCells: {
            range: {
              sheetId: sheet.sheetId,
              startRowIndex: mergeStartRowIndex,
              endRowIndex: currentRowsEndIndex,
              startColumnIndex: dateWeekColumnIndex,
              endColumnIndex: dateWeekColumnIndex + 1,
            },
            mergeType: "MERGE_ALL",
          },
        });
      }
      await googleApi(
        `spreadsheets/${encodeURIComponent(spreadsheetId)}:batchUpdate`,
        {
          method: "POST",
          body: JSON.stringify({ requests }),
        },
      );
      return jsonResponse({
        appended: rows.length,
        currentMeetingStartRowNumber: markerRowNumber,
      });
    }

    if (action === "values") {
      const isSilMasterlist = normalizeHeader(assignment.category) === "sil" &&
        normalizeHeader(assignment.spreadsheet_name) ===
          "greatsolomonmasterlist2026" &&
        normalizeHeader(sheetName) === "masterlist2026";
      const isReportsSilMasterlist =
        normalizeHeader(assignment.category) === "others" &&
        normalizeHeader(assignment.spreadsheet_name) ===
          "greatsolomonmasterlist2026" &&
        normalizeHeader(sheetName) === "masterlist2026";
      const isReportsMasterlistTemplate =
        normalizeHeader(assignment.category) === "others" &&
        normalizeHeader(assignment.spreadsheet_name) ===
          "greatsolomonmasterlist2026" &&
        normalizeHeader(sheetName) === "masterlisttemplate";
      const isReportsSeparatedSheet =
        normalizeHeader(assignment.category) === "others" &&
        normalizeHeader(assignment.spreadsheet_name) ===
          "greatsolomonmasterlist2026" &&
        normalizeHeader(sheetName) === "separated";
      const isMasterlistTemplate =
        normalizeHeader(assignment.category) === "masterlist" &&
        normalizeHeader(sheetName) === "masterlisttemplate";
      const isAttendanceDashboard =
        normalizeHeader(assignment.category) === "attendance";
      let rangeSuffix = isSilMasterlist
        ? "A1:AG10000"
        : isReportsSilMasterlist || isReportsMasterlistTemplate ||
            isReportsSeparatedSheet ||
            isMasterlistTemplate
        ? "A1:AQ10000"
        : "A1:Z10000";
      if (isAttendanceDashboard) {
        const sheetColumnCount = sheet.gridProperties?.columnCount;
        const scanEndColumnIndex = typeof sheetColumnCount === "number"
          ? Math.min(sheetColumnCount - 1, googleSheetsMaxColumnIndex)
          : googleSheetsMaxColumnIndex;
        const headerRange = sheetRange(
          sheetName,
          `A1:${spreadsheetColumnName(scanEndColumnIndex)}50`,
        );
        const headerResult = await googleApi(
          `spreadsheets/${encodeURIComponent(spreadsheetId)}/values/${headerRange}`,
        );
        const headerValues = Array.isArray(headerResult.values)
          ? headerResult.values as unknown[][]
          : [];
        let lastUsedColumnIndex = attendanceMaxColumnIndex;
        headerValues.forEach((row) => {
          if (!Array.isArray(row)) return;
          row.forEach((cell, index) => {
            if (hasCellData(cell)) {
              lastUsedColumnIndex = Math.max(lastUsedColumnIndex, index);
            }
          });
        });
        rangeSuffix =
          `A1:${spreadsheetColumnName(lastUsedColumnIndex)}10000`;
      }
      const sheetRowCount = sheet.gridProperties?.rowCount;
      if (typeof sheetRowCount === "number" && sheetRowCount > 0) {
        rangeSuffix = rangeSuffix.replace(/10000$/, String(sheetRowCount));
      }
      if (
        normalizeHeader(assignment.category) === "dashboard5" &&
        normalizeHeader(sheetName) === "idr"
      ) {
        const idrRange = sheetRange(
          sheetName,
          `A1:Z${sheetRowCount || 10000}`,
        );
        const idrResult = await googleApi(
          `spreadsheets/${encodeURIComponent(spreadsheetId)}/values/${idrRange}`,
        );
        const idrRows = Array.isArray(idrResult.values)
          ? idrResult.values as unknown[][]
          : [];
        const headerRows = idrRows.slice(0, 8);
        while (headerRows.length < 8) headerRows.push([]);
        return jsonResponse({
          values: [...headerRows, [], ...idrRows.slice(9)],
        });
      }
      const range = sheetRange(sheetName, rangeSuffix);
      const masterlistTemplateName = normalizeHeader(assignment.category) === "masterlist"
        ? metadata.sheets?.find((item) =>
          normalizeHeader(item.properties?.title) === "masterlisttemplate"
        )?.properties?.title
        : undefined;
      const currentSheetIsMasterlistTemplate = Boolean(
        masterlistTemplateName &&
          normalizeHeader(sheetName) === normalizeHeader(masterlistTemplateName),
      );
      const masterlistStatusPromise = masterlistTemplateName &&
          !currentSheetIsMasterlistTemplate
        ? googleApi(
          `spreadsheets/${encodeURIComponent(spreadsheetId)}/values/${
            sheetRange(masterlistTemplateName, "AQ6:AQ")
          }`,
        ).then((statusResult) =>
          countMasterlistStatusValues(statusResult.values)
        )
        : Promise.resolve(null);
      const needsRawValues = isSilMasterlist || isReportsSilMasterlist;
      const rawQuery = new URLSearchParams({
        valueRenderOption: "UNFORMATTED_VALUE",
      });
      const [result, rawResult, masterlistStatusResult] = await Promise.all([
        googleApi(
          `spreadsheets/${encodeURIComponent(spreadsheetId)}/values/${range}`,
        ),
        needsRawValues
          ? googleApi(
            `spreadsheets/${
              encodeURIComponent(spreadsheetId)
            }/values/${range}?${rawQuery}`,
          )
          : Promise.resolve(null),
        masterlistStatusPromise,
      ]);
      const values = Array.isArray(result.values)
        ? result.values as unknown[][]
        : [];
      const rawValues = rawResult && Array.isArray(rawResult.values)
        ? rawResult.values
        : undefined;
      const masterlistStatusCounts = currentSheetIsMasterlistTemplate
        ? countMasterlistStatusValues(values.slice(5), 42)
        : masterlistStatusResult;
      return jsonResponse({
        ...result,
        ...(rawValues ? { rawValues } : {}),
        masterlistStatusCounts,
      });
    }

    if (action === "append" || action === "update") {
      if (normalizeHeader(assignment.category) === "leavemonitoring") {
        throw new HttpError(
          403,
          "Use the leave-entry actions to edit the LEAVE MONITORING tab.",
        );
      }
      let changes = parseChanges(
        body.changes,
        action === "append" ? appendFields : updateFields,
      );
      if (action === "append" && !changes.some((change) => change.field === "empcode")) {
        throw new HttpError(400, "EMPCODE is required when adding an employee.");
      }
      const needsOptions = changes.some((change) =>
        (change.field === "areaassignmentsection" ||
          change.field === "position") && change.value
      );
      const options = needsOptions
        ? await getDropdownOptions(
          assignment.spreadsheet_name || assignment.spreadsheet_id,
        )
        : { areaAssignments: [], positions: [] };
      const dashboardDropdownOptions = await getDashboardDropdownOptions(
        normalizeHeader(assignment.category),
        spreadsheetId,
      );
      changes = validateChanges(
        changes,
        options,
        dashboardDropdownOptions.options,
        dashboardDropdownOptions.hiddenOptions,
      );
      if (action === "append") {
        const empCode = requireEmployeeCode(
          changes.find((change) => change.field === "empcode")?.value,
        );
        const fullnameChange = changes.find((change) =>
          change.field === "fullname"
        );
        if (!fullnameChange) {
          throw new HttpError(400, "FULL NAME is required when adding an employee.");
        }
        const mikaSheet = (metadata.sheets || []).find((item) =>
          ["mika", "mikasheet"].includes(
            normalizeHeader(item.properties?.title),
          )
        );
        const mikaSheetName = mikaSheet?.properties?.title;
        if (!mikaSheetName) {
          throw new HttpError(404, 'The "MIKA" tab could not be found.');
        }
        const mikaValuesResult = await googleApi(
          `spreadsheets/${encodeURIComponent(spreadsheetId)}/values/${
            sheetRange(mikaSheetName, "A3:B")
          }`,
        );
        const mikaEmployee = findMikaEmployee(
          Array.isArray(mikaValuesResult.values)
            ? mikaValuesResult.values as unknown[][]
            : [],
          empCode,
        );
        if (!mikaEmployee.found || !mikaEmployee.employee.fullname) {
          throw new HttpError(
            404,
            `Employee code "${empCode}" was not found with a FULL NAME in MIKA.`,
          );
        }
        fullnameChange.value = mikaEmployee.employee.fullname.toUpperCase();
      }
      const table = await getEmployeeTable(spreadsheetId, sheetName);
      const columnChanges = changes.map((change) => ({
        ...change,
        columnIndex: headerColumnIndex(table, change.field),
      }));

      if (action === "append") {
        const empCode = requireEmployeeCode(
          changes.find((change) => change.field === "empcode")?.value,
        );
        if (matchingEmployeeRows(table, empCode).length) {
          throw new HttpError(409, "That EMPCODE is already in use.");
        }
        const rowCount = sheet.gridProperties?.rowCount;
        if (typeof rowCount !== "number") {
          throw new HttpError(500, "Could not determine the MANNING tab row count.");
        }
        const rowIndex = table.values.length;
        const requests: Record<string, unknown>[] = [];
        if (rowIndex >= rowCount) {
          requests.push({
            appendDimension: {
              sheetId: sheet.sheetId,
              dimension: "ROWS",
              length: rowIndex - rowCount + 1,
            },
          });
        }
        for (const change of columnChanges) {
          requests.push({
            updateCells: {
              range: {
                sheetId: sheet.sheetId,
                startRowIndex: rowIndex,
                endRowIndex: rowIndex + 1,
                startColumnIndex: change.columnIndex,
                endColumnIndex: change.columnIndex + 1,
              },
              rows: [{ values: [googleCellData(change)] }],
              fields: googleCellFields(change),
            },
          });
        }
        const result = await googleApi(
          `spreadsheets/${encodeURIComponent(spreadsheetId)}:batchUpdate`,
          {
            method: "POST",
            body: JSON.stringify({ requests }),
          },
        );
        return jsonResponse(result);
      }

      const empCode = requireEmployeeCode(body.empCode);
      const rowIndex = uniqueEmployeeRow(table, empCode);
      const newEmpCode = changes.find((change) => change.field === "empcode")
        ?.value;
      if (
        newEmpCode &&
        matchingEmployeeRows(table, newEmpCode).some((match) => match !== rowIndex)
      ) {
        throw new HttpError(409, "That EMPCODE is already in use.");
      }
      let updateResult: Record<string, unknown> = {};
      if (columnChanges.length) {
        const updateRequests: Record<string, unknown>[] = columnChanges.map((change) => ({
          updateCells: {
            range: {
              sheetId: sheet.sheetId,
              startRowIndex: rowIndex,
              endRowIndex: rowIndex + 1,
              startColumnIndex: change.columnIndex,
              endColumnIndex: change.columnIndex + 1,
            },
            rows: [{ values: [googleCellData(change)] }],
            fields: googleCellFields(change),
          },
        }));
        updateResult = await googleApi(
          `spreadsheets/${encodeURIComponent(spreadsheetId)}:batchUpdate`,
          { method: "POST", body: JSON.stringify({ requests: updateRequests }) },
        );
      }

      let evaluatedTable = table;
      if (columnChanges.length) {
        try {
          evaluatedTable = await getEmployeeTable(spreadsheetId, sheetName);
        } catch (error) {
          const message = error instanceof Error ? error.message : String(error);
          throw new HttpError(
            502,
            `Row updated, but formula results could not be checked. It remains in MANNING. ${message}`,
          );
        }
      }
      let transferState: {
        table: EmployeeTable;
        rowIndex: number;
        requirements: string[];
      };
      try {
        transferState = await waitForFormulaTransferValues(
          spreadsheetId,
          sheetName,
          empCode,
          evaluatedTable,
          columnChanges.length > 0,
        );
      } catch (error) {
        const message = error instanceof Error ? error.message : String(error);
        throw new HttpError(
          502,
          `Row updated, but formula results could not be checked. It remains in MANNING. ${message}`,
        );
      }
      evaluatedTable = transferState.table;
      const evaluatedRowIndex = transferState.rowIndex;
      const transferRequirements = transferState.requirements;
      const shouldTransfer = transferRequirements.length === 0;
      if (!shouldTransfer) {
        return jsonResponse({
          ...updateResult,
          unchanged: columnChanges.length === 0,
          transferred: false,
          transferRequirements,
        });
      }

      const requests: Record<string, unknown>[] = [];
      const inactiveSheets = (metadata.sheets || []).filter((item) =>
        normalizeHeader(item.properties?.title) === "inactive"
      );
      if (inactiveSheets.length !== 1) {
        throw new HttpError(
          400,
          "Could not uniquely find the INACTIVE sheet. The row was updated and remains in MANNING.",
        );
      }
      const inactiveSheetName = inactiveSheets[0].properties?.title;
      if (!inactiveSheetName) {
        throw new HttpError(
          400,
          "The INACTIVE sheet is missing its tab name. The row was updated and remains in MANNING.",
        );
      }
      const inactiveSheet = findSheet(metadata, inactiveSheetName);
      const inactiveTable = await getEmployeeTable(
        spreadsheetId,
        inactiveSheetName,
      );
      const destinationRows = matchingEmployeeRows(inactiveTable, empCode);
      if (destinationRows.length > 1) {
        throw new HttpError(
          409,
          `EMPCODE ${empCode} appears more than once in INACTIVE. The row was updated and remains in MANNING.`,
        );
      }
      const mappings = transferColumnMappings(
        evaluatedTable.headers,
        inactiveTable.headers,
      );
      if (
        !mappings.some(({ sourceIndex, destinationIndex }) =>
          sourceIndex === evaluatedTable.empCodeColumnIndex &&
          normalizeHeader(inactiveTable.headers[destinationIndex]) === "empcode"
        )
      ) {
        throw new HttpError(
          400,
          "Could not safely match EMPCODE between MANNING and INACTIVE. The row was updated and remains in MANNING.",
        );
      }
      const destinationRowIndex = destinationRows[0] ??
        nextAvailableRowIndex(inactiveTable);
      const inactiveRowCount = inactiveSheet.gridProperties?.rowCount;
      if (typeof inactiveRowCount !== "number") {
        throw new HttpError(
          500,
          "Could not determine the INACTIVE sheet row count. The row was updated and remains in MANNING.",
        );
      }
      if (!destinationRows.length && destinationRowIndex >= inactiveRowCount) {
        requests.push({
          appendDimension: {
            sheetId: inactiveSheet.sheetId,
            dimension: "ROWS",
            length: destinationRowIndex - inactiveRowCount + 1,
          },
        });
      }
      mappings.forEach(({ sourceIndex, destinationIndex }) => {
        requests.push({
          copyPaste: {
            source: {
              sheetId: sheet.sheetId,
              startRowIndex: evaluatedRowIndex,
              endRowIndex: evaluatedRowIndex + 1,
              startColumnIndex: sourceIndex,
              endColumnIndex: sourceIndex + 1,
            },
            destination: {
              sheetId: inactiveSheet.sheetId,
              startRowIndex: destinationRowIndex,
              endRowIndex: destinationRowIndex + 1,
              startColumnIndex: destinationIndex,
              endColumnIndex: destinationIndex + 1,
            },
            pasteType: "PASTE_NORMAL",
            pasteOrientation: "NORMAL",
          },
        });
      });
      try {
        await googleApi(
          `spreadsheets/${encodeURIComponent(spreadsheetId)}:batchUpdate`,
          { method: "POST", body: JSON.stringify({ requests }) },
        );
      } catch (error) {
        const message = error instanceof Error ? error.message : String(error);
        if (/protected/i.test(message)) {
          throw new HttpError(
            403,
            `Row updated, but transfer was blocked because the INACTIVE destination cells are protected. The row remains in MANNING. Ask the spreadsheet owner to allow the configured service account to edit those cells or unprotect them. ${message}`,
          );
        }
        throw error;
      }
      let verifiedDestinationRows: number[] = [];
      try {
        for (const delay of [0, 250, 500, 750]) {
          if (delay) {
            await new Promise<void>((resolve) => setTimeout(resolve, delay));
          }
          const verifiedTable = await getEmployeeTable(
            spreadsheetId,
            inactiveSheetName,
          );
          verifiedDestinationRows = matchingEmployeeRows(
            verifiedTable,
            empCode,
          );
          if (verifiedDestinationRows.length > 1) {
            throw new HttpError(
              409,
              `EMPCODE ${empCode} appears more than once in INACTIVE after copying. The row remains in MANNING.`,
            );
          }
          if (verifiedDestinationRows.length === 1) break;
        }
      } catch (error) {
        if (error instanceof HttpError) throw error;
        const message = error instanceof Error ? error.message : String(error);
        throw new HttpError(
          502,
          `Could not verify the INACTIVE copy. The row remains in MANNING; check INACTIVE before retrying. ${message}`,
        );
      }
      if (verifiedDestinationRows.length !== 1) {
        throw new HttpError(
          502,
          "The row was not confirmed in INACTIVE after copying. It remains in MANNING; no source row was deleted.",
        );
      }
      const destinationRowNumber = verifiedDestinationRows[0] + 1;
      let sourceRowIndexToDelete: number;
      try {
        const sourceTable = await getEmployeeTable(spreadsheetId, sheetName);
        sourceRowIndexToDelete = uniqueEmployeeRow(sourceTable, empCode);
      } catch (error) {
        const message = error instanceof Error ? error.message : String(error);
        throw new HttpError(
          502,
          `The row was copied to INACTIVE row ${destinationRowNumber}, but could not be safely located for removal from MANNING. It may now exist in both sheets. ${message}`,
        );
      }
      let deleteResult: Record<string, unknown>;
      try {
        deleteResult = await googleApi(
          `spreadsheets/${encodeURIComponent(spreadsheetId)}:batchUpdate`,
          {
            method: "POST",
            body: JSON.stringify({
              requests: [{
                deleteDimension: {
                  range: {
                    sheetId: sheet.sheetId,
                    dimension: "ROWS",
                    startIndex: sourceRowIndexToDelete,
                    endIndex: sourceRowIndexToDelete + 1,
                  },
                },
              }],
            }),
          },
        );
      } catch (error) {
        const message = error instanceof Error ? error.message : String(error);
        throw new HttpError(
          502,
          `The row was copied to INACTIVE row ${destinationRowNumber}, but could not be deleted from MANNING. It remains in both sheets. ${message}`,
        );
      }
      return jsonResponse({
        ...deleteResult,
        transferred: true,
        transferRequirements,
        destinationRow: destinationRowNumber,
      });
    }

    if (action === "delete") {
      const empCode = requireEmployeeCode(body.empCode);
      const table = await getEmployeeTable(spreadsheetId, sheetName);
      const rowIndex = uniqueEmployeeRow(table, empCode);
      const result = await googleApi(
        `spreadsheets/${encodeURIComponent(spreadsheetId)}:batchUpdate`,
        {
          method: "POST",
          body: JSON.stringify({
            requests: [{
              deleteDimension: {
                range: {
                  sheetId: sheet.sheetId,
                  dimension: "ROWS",
                  startIndex: rowIndex,
                  endIndex: rowIndex + 1,
                },
              },
            }],
          }),
        },
      );
      return jsonResponse(result);
    }

    throw new HttpError(400, "Unsupported spreadsheet action.");
  } catch (error) {
    return errorResponse(error);
  }
});
