import { adminClient, requireMasterAdmin } from "../_shared/auth.ts";
import {
  corsHeaders,
  errorResponse,
  HttpError,
  jsonResponse,
  readJson,
} from "../_shared/http.ts";
import { googleApi, spreadsheetMetadataPath } from "../_shared/google.ts";

const usernamePattern = /^[a-z0-9._-]{3,30}$/;
const dashboardCategories = new Map([
  ["manning", "MANNING"],
  ["masterlist", "MASTERLIST"],
  ["sil", "SIL"],
  ["attendance", "ATTENDANCE"],
  ["dashboard1", "DASHBOARD 1"],
  ["dashboard2", "DASHBOARD 2"],
  ["dashboard3", "DASHBOARD 3"],
  ["dashboard4", "DASHBOARD 4"],
  ["dashboard5", "DASHBOARD 5"],
  ["others", "OTHERS"],
  ["leavemonitoring", "LEAVE MONITORING"],
]);
const attendanceSheetNames = [
  "Attendance Cross Training",
  "Attendance Reliever",
];
const attendanceDestinationNames = [
  "COORDINATOR / SALESMARKETING",
  "FG / FGSANDOVAL / TRANSPORT",
  "FLO / RM / PREWEIGHING / PM / WASHING",
  "WIP / COMPLIANCE",
];
const attendanceSyncCategories = new Set(["attendance", "manning"]);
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

function normalizeDashboardCategory(value: unknown): string {
  return String(value ?? "").toLowerCase().replace(/[^a-z0-9]/g, "");
}

function attendanceMigrationMetadataPath(spreadsheetId: string): string {
  const query = new URLSearchParams({
    fields: "sheets.properties(sheetId,title,hidden)",
  });
  return `spreadsheets/${encodeURIComponent(spreadsheetId)}?${query}`;
}

function requiredText(
  value: unknown,
  label: string,
  maxLength: number,
): string {
  if (typeof value !== "string") {
    throw new HttpError(400, `${label} is required.`);
  }
  const text = value.trim();
  if (!text || text.length > maxLength) {
    throw new HttpError(
      400,
      `${label} is required and must be at most ${maxLength} characters.`,
    );
  }
  return text;
}

function spreadsheetIdFromInput(value: unknown): string {
  const input = requiredText(value, "Google spreadsheet URL or ID", 500);
  const match = input.match(
    /^https?:\/\/docs\.google\.com\/spreadsheets\/d\/([a-zA-Z0-9_-]+)/i,
  );
  const id = match ? match[1] : input;
  if (!/^[a-zA-Z0-9_-]{10,}$/.test(id)) {
    throw new HttpError(
      400,
      "Enter a valid Google Sheets URL or spreadsheet ID.",
    );
  }
  return id;
}

function requiredUserId(value: unknown): string {
  const userId = requiredText(value, "Account", 36);
  if (
    !/^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i
      .test(userId)
  ) {
    throw new HttpError(400, "Choose a valid account.");
  }
  return userId;
}

function requiredDashboardCategory(value: unknown, label: string): string {
  const category = requiredText(value, label, 80);
  const normalized = normalizeDashboardCategory(category);
  const canonical = dashboardCategories.get(normalized);
  if (!canonical) {
    throw new HttpError(
      400,
      `${label} must be MANNING, SIL, MASTERLIST, ATTENDANCE, OTHERS, LEAVE MONITORING, or DASHBOARD 1, DASHBOARD 2, DASHBOARD 3, DASHBOARD 4, or DASHBOARD 5.`,
    );
  }
  return canonical;
}

function requiredSheetNames(value: unknown, legacyValue: unknown): string[] {
  const entries = Array.isArray(value)
    ? value
    : typeof value === "string"
    ? value.split(/\r?\n/)
    : typeof legacyValue === "string"
    ? [legacyValue]
    : [];
  const names = entries.map((entry) => {
    if (typeof entry !== "string") {
      throw new HttpError(400, "Sheet tab names must be text.");
    }
    return entry.trim();
  }).filter(Boolean);
  const uniqueNames = [...new Set(names)];
  if (!uniqueNames.length) {
    throw new HttpError(400, "Enter at least one allowed sheet tab name.");
  }
  if (uniqueNames.length > 50 || uniqueNames.some((name) => name.length > 100)) {
    throw new HttpError(
      400,
      "Enter up to 50 sheet tab names, with each name at most 100 characters.",
    );
  }
  return uniqueNames;
}

async function verifySpreadsheetAccess(
  spreadsheetId: string,
  sheetNames: string[],
): Promise<string> {
  let spreadsheet: Record<string, unknown>;
  try {
    spreadsheet = await googleApi(spreadsheetMetadataPath(spreadsheetId));
  } catch (error) {
    const message = error instanceof Error
      ? error.message
      : "Google Sheets could not access the spreadsheet.";
    throw new HttpError(
      400,
      `Could not verify this spreadsheet. Share it with the configured Google service account as an Editor, then try again. ${message}`,
    );
  }
  const sheets = Array.isArray(spreadsheet.sheets) ? spreadsheet.sheets : [];
  const availableNames = new Set(sheets.flatMap((sheet) => {
    const properties =
      (sheet as { properties?: { title?: string } }).properties;
    return typeof properties?.title === "string" ? [properties.title] : [];
  }));
  const missingNames = sheetNames.filter((sheetName) =>
    !availableNames.has(sheetName)
  );
  if (missingNames.length) {
    throw new HttpError(
      400,
      `The spreadsheet does not contain these tab name(s): ${missingNames.join(", ")}.`,
    );
  }
  const properties = spreadsheet.properties as { title?: unknown } | undefined;
  return typeof properties?.title === "string" && properties.title.trim()
    ? properties.title.trim()
    : spreadsheetId;
}

async function ensureLeaveMonitoringTab(
  category: string,
  spreadsheetId: string,
  sheetNames: string[],
): Promise<void> {
  if (normalizeDashboardCategory(category) !== "leavemonitoring") return;
  if (
    sheetNames.length !== 1 ||
    normalizeDashboardCategory(sheetNames[0]) !== "leavemonitoring"
  ) {
    throw new HttpError(
      400,
      'LEAVE MONITORING assignments must use only the "LEAVE MONITORING" tab.',
    );
  }

  const metadataPath = spreadsheetMetadataPath(spreadsheetId);
  let spreadsheet = await googleApi(metadataPath) as {
    properties?: { title?: string };
    sheets?: Array<{ properties?: { title?: string; sheetId?: number } }>;
  };
  if (
    normalizeDashboardCategory(spreadsheet.properties?.title) !==
      "gsattendancereport"
  ) {
    throw new HttpError(
      400,
      'LEAVE MONITORING must use the "GS ATTENDANCE REPORT" spreadsheet.',
    );
  }

  let leaveSheet = spreadsheet.sheets?.find((item) =>
    normalizeDashboardCategory(item.properties?.title) === "leavemonitoring"
  );
  if (!leaveSheet) {
    await googleApi(
      `spreadsheets/${encodeURIComponent(spreadsheetId)}:batchUpdate`,
      {
        method: "POST",
        body: JSON.stringify({
          requests: [{
            addSheet: { properties: { title: "LEAVE MONITORING" } },
          }],
        }),
      },
    );
    spreadsheet = await googleApi(metadataPath) as typeof spreadsheet;
    leaveSheet = spreadsheet.sheets?.find((item) =>
      normalizeDashboardCategory(item.properties?.title) === "leavemonitoring"
    );
  }
  const sheetId = leaveSheet?.properties?.sheetId;
  const leaveSheetTitle = leaveSheet?.properties?.title;
  if (typeof sheetId !== "number" || !leaveSheetTitle) {
    throw new HttpError(500, "Could not initialize the LEAVE MONITORING tab.");
  }

  const range = encodeURIComponent(
    `'${leaveSheetTitle.replace(/'/g, "''")}'!A1:O10000`,
  );
  const valuesResult = await googleApi(
    `spreadsheets/${encodeURIComponent(spreadsheetId)}/values/${range}`,
  );
  const values = Array.isArray(valuesResult.values)
    ? valuesResult.values as unknown[][]
    : [];
  const existingHeaders = Array.isArray(values[0])
    ? values[0].map((value) => String(value ?? "").trim())
    : [];
  const hasHeader = existingHeaders.some(Boolean);
  if (!hasHeader) {
    if (values.slice(1).some((row) =>
      Array.isArray(row) && row.some((value) => String(value ?? "").trim())
    )) {
      throw new HttpError(
        409,
        "The LEAVE MONITORING tab contains data but has no header row.",
      );
    }
    await googleApi(
      `spreadsheets/${encodeURIComponent(spreadsheetId)}:batchUpdate`,
      {
        method: "POST",
        body: JSON.stringify({
          requests: [{
            updateCells: {
              range: {
                sheetId,
                startRowIndex: 0,
                endRowIndex: 1,
                startColumnIndex: 0,
                endColumnIndex: leaveMonitoringHeaders.length,
              },
              rows: [{
                values: leaveMonitoringHeaders.map((header) => ({
                  userEnteredValue: { stringValue: header },
                })),
              }],
              fields: "userEnteredValue",
            },
          }],
        }),
      },
    );
    return;
  }

  if (
    leaveMonitoringHeaders.some((header, index) =>
      normalizeDashboardCategory(existingHeaders[index]) !==
        normalizeDashboardCategory(header)
    ) ||
    existingHeaders.length !== leaveMonitoringHeaders.length
  ) {
    throw new HttpError(
      409,
      "The LEAVE MONITORING tab has headers that do not match the required columns.",
    );
  }
}

function authEmail(username: string): string {
  return `${username}@users.madam.invalid`;
}

async function passwordHash(password: string): Promise<string> {
  const digest = new Uint8Array(
    await crypto.subtle.digest("SHA-256", new TextEncoder().encode(password)),
  );
  return Array.from(digest, (byte) => byte.toString(16).padStart(2, "0")).join(
    "",
  );
}

function generateTemporaryPassword(): string {
  const randomBytes = crypto.getRandomValues(new Uint8Array(18));
  return Array.from(
    randomBytes,
    (byte) => byte.toString(16).padStart(2, "0"),
  ).join("");
}

async function ensureUsernameAvailable(username: string): Promise<void> {
  const { data: profiles, error } = await adminClient
    .from("profiles")
    .select("username");
  if (error) {
    throw new HttpError(500, "Could not check whether that username is available.");
  }
  if (
    (profiles || []).some((profile) =>
      String(profile.username).toLowerCase() === username
    )
  ) {
    throw new HttpError(409, "That username is already in use.");
  }
}

async function listUsers() {
  const [
    { data: profiles, error: profileError },
    { data: dashboards, error: dashboardError },
  ] = await Promise.all([
    adminClient
      .from("profiles")
      .select("id, username, role, must_change_password, created_at")
      .order("username"),
    adminClient
      .from("user_dashboards")
      .select("user_id, category, spreadsheet_id, spreadsheet_name, sheet_name, allowed_sheets"),
  ]);
  if (profileError || dashboardError) {
    throw new HttpError(500, "Could not load user accounts.");
  }

  return (profiles || []).map((profile) => ({
    ...profile,
    dashboards: (dashboards || []).filter((dashboard) =>
      dashboard.user_id === profile.id
    ),
  }));
}

async function migrateAttendanceSheets() {
  const { data: assignments, error: assignmentError } = await adminClient
    .from("user_dashboards")
    .select(
      "user_id, category, spreadsheet_id, spreadsheet_name, sheet_name, allowed_sheets",
    );
  if (assignmentError || !assignments) {
    throw new HttpError(500, "Could not load spreadsheet assignments.");
  }

  const relevantAssignments = assignments.filter((assignment) =>
    attendanceSyncCategories.has(
      normalizeDashboardCategory(assignment.category),
    )
  );
  const sourceIds = [...new Set(relevantAssignments
    .filter((assignment) =>
      normalizeDashboardCategory(assignment.spreadsheet_name) === "mainfile"
    )
    .map((assignment) => assignment.spreadsheet_id))];
  if (sourceIds.length !== 1) {
    throw new HttpError(
      409,
      "Expected exactly one assigned MAIN FILE spreadsheet; no tabs were moved.",
    );
  }
  const sourceSpreadsheetId = sourceIds[0];
  const destinationIds = new Map<string, string>();
  for (const destinationName of attendanceDestinationNames) {
    const matchingIds = [...new Set(relevantAssignments
      .filter((assignment) =>
        normalizeDashboardCategory(assignment.spreadsheet_name) ===
          normalizeDashboardCategory(destinationName)
      )
      .map((assignment) => assignment.spreadsheet_id))];
    if (matchingIds.length !== 1 || matchingIds[0] === sourceSpreadsheetId) {
      throw new HttpError(
        409,
        `Expected exactly one distinct assigned spreadsheet named "${destinationName}"; no tabs were moved.`,
      );
    }
    destinationIds.set(destinationName, matchingIds[0]);
  }
  if (new Set(destinationIds.values()).size !== attendanceDestinationNames.length) {
    throw new HttpError(
      409,
      "The four attendance destinations must be different spreadsheets; no tabs were moved.",
    );
  }

  const sourceMetadata = await googleApi(
    attendanceMigrationMetadataPath(sourceSpreadsheetId),
  ) as {
    sheets?: Array<{ properties?: { sheetId?: number; title?: string } }>;
  };
  const sourceSheets: Array<{ sheetId: number; title: string }> = [];
  for (const requestedName of attendanceSheetNames) {
    const matches = (sourceMetadata.sheets || []).filter((item) =>
      normalizeDashboardCategory(item.properties?.title) ===
        normalizeDashboardCategory(requestedName)
    );
    if (matches.length > 1) {
      throw new HttpError(
        409,
        `Multiple "${requestedName}" tabs exist in MAIN FILE; no tabs were moved.`,
      );
    }
    if (!matches.length) continue;
    const properties = matches[0].properties;
    if (typeof properties?.sheetId !== "number") {
      throw new HttpError(
        409,
        `Could not identify "${requestedName}" in MAIN FILE; no tabs were moved.`,
      );
    }
    sourceSheets.push({
      sheetId: properties.sheetId,
      title: properties.title || requestedName,
    });
  }
  const sourceTabsAlreadyMoved = sourceSheets.length === 0;
  if (!sourceTabsAlreadyMoved && sourceSheets.length !== attendanceSheetNames.length) {
    throw new HttpError(
      409,
      "Only one attendance tab remains in MAIN FILE. No further changes were made.",
    );
  }

  const destinationMetadata = new Map<string, {
    spreadsheetId: string;
    existingSheets: Map<string, {
      sheetId: number;
      title: string;
      hidden: boolean;
    }>;
  }>();
  for (const destinationName of attendanceDestinationNames) {
    const spreadsheetId = destinationIds.get(destinationName)!;
    const metadata = await googleApi(
      attendanceMigrationMetadataPath(spreadsheetId),
    ) as {
      sheets?: Array<{
        properties?: {
          sheetId?: number;
          title?: string;
          hidden?: boolean;
        };
      }>;
    };
    const sheets = metadata.sheets || [];
    const existingSheets = new Map<string, {
      sheetId: number;
      title: string;
      hidden: boolean;
    }>();
    const expectedTitles = sourceTabsAlreadyMoved
      ? attendanceSheetNames
      : sourceSheets.map((sourceSheet) => sourceSheet.title);
    for (const expectedTitle of expectedTitles) {
      const matches = sheets.filter((item) =>
        normalizeDashboardCategory(item.properties?.title) ===
          normalizeDashboardCategory(expectedTitle)
      );
      if (matches.length > 1) {
        throw new HttpError(
          409,
          `Multiple matching tabs for "${expectedTitle}" exist in "${destinationName}". No tabs were moved.`,
        );
      }
      if (matches.length === 1) {
        const properties = matches[0].properties;
        if (typeof properties?.sheetId !== "number") {
          throw new HttpError(
            500,
            `Could not identify the existing "${expectedTitle}" tab in "${destinationName}". No tabs were moved.`,
          );
        }
        existingSheets.set(normalizeDashboardCategory(expectedTitle), {
          sheetId: properties.sheetId,
          title: properties.title || expectedTitle,
          hidden: Boolean(properties.hidden),
        });
      }
    }
    if (
      sourceTabsAlreadyMoved &&
      attendanceSheetNames.some((name) =>
        !existingSheets.has(normalizeDashboardCategory(name))
      )
    ) {
      throw new HttpError(
        409,
        `MAIN FILE no longer contains the attendance tabs, and "${destinationName}" is missing a copy. No assignments were changed.`,
      );
    }
    destinationMetadata.set(destinationName, { spreadsheetId, existingSheets });
  }

  const createdCopies: Array<{
    spreadsheetId: string;
    sheetId: number;
    sourceTitle: string;
    backupSheetId?: number;
    backupTitle?: string;
    backupWasHidden?: boolean;
  }> = [];
  const updatedAssignments: Array<{
    user_id: string;
    category: string;
    spreadsheet_id: string;
    spreadsheet_name: string;
    sheet_name: string;
    allowed_sheets: string[];
    deleted: boolean;
  }> = [];
  try {
    if (!sourceTabsAlreadyMoved) {
      for (const destinationName of attendanceDestinationNames) {
        const destination = destinationMetadata.get(destinationName)!;
        for (const sourceSheet of sourceSheets) {
          const copied = await googleApi(
            `spreadsheets/${encodeURIComponent(sourceSpreadsheetId)}/sheets/${sourceSheet.sheetId}:copyTo`,
            {
              method: "POST",
              body: JSON.stringify({
                destinationSpreadsheetId: destination.spreadsheetId,
              }),
            },
          ) as { sheetId?: number };
          if (typeof copied.sheetId !== "number") {
            throw new HttpError(
              502,
              `Google Sheets did not return the copied tab ID for "${sourceSheet.title}".`,
            );
          }
          createdCopies.push({
            spreadsheetId: destination.spreadsheetId,
            sheetId: copied.sheetId,
            sourceTitle: sourceSheet.title,
          });
          const existingSheet = destination.existingSheets.get(
            normalizeDashboardCategory(sourceSheet.title),
          );
          const backupTitle = existingSheet
            ? `_MADAM_BACKUP_${Date.now()}_${copied.sheetId}`
            : undefined;
          const copyRecord = createdCopies[createdCopies.length - 1];
          if (existingSheet && backupTitle) {
            copyRecord.backupSheetId = existingSheet.sheetId;
            copyRecord.backupTitle = backupTitle;
            copyRecord.backupWasHidden = existingSheet.hidden;
          }
          const renameRequests: Array<Record<string, unknown>> = [];
          if (existingSheet && backupTitle) {
            renameRequests.push({
              updateSheetProperties: {
                properties: {
                  sheetId: existingSheet.sheetId,
                  title: backupTitle,
                  hidden: true,
                },
                fields: "title,hidden",
              },
            });
          }
          renameRequests.push({
            updateSheetProperties: {
              properties: {
                sheetId: copied.sheetId,
                title: sourceSheet.title,
              },
              fields: "title",
            },
          });
          await googleApi(
            `spreadsheets/${encodeURIComponent(destination.spreadsheetId)}:batchUpdate`,
            {
              method: "POST",
              body: JSON.stringify({
                requests: renameRequests,
              }),
            },
          );
          destination.existingSheets.set(
            normalizeDashboardCategory(sourceSheet.title),
            { sheetId: copied.sheetId, title: sourceSheet.title, hidden: false },
          );
        }
      }
    }

    for (const assignment of relevantAssignments) {
      const destinationName = attendanceDestinationNames.find((name) =>
        destinationIds.get(name) === assignment.spreadsheet_id
      );
      const isSourceAssignment =
        assignment.spreadsheet_id === sourceSpreadsheetId;
      if (!destinationName && !isSourceAssignment) continue;
      const previousAllowedSheets = Array.isArray(assignment.allowed_sheets)
        ? [...assignment.allowed_sheets]
        : [];
      let nextAllowedSheets: string[];
      if (destinationName) {
        const destination = destinationMetadata.get(destinationName)!;
        const exactTitles = attendanceSheetNames.map((name) =>
          destination.existingSheets.get(
            normalizeDashboardCategory(name),
          )?.title
        );
        const validTitles = exactTitles.filter(
          (name): name is string => typeof name === "string",
        );
        if (validTitles.length !== attendanceSheetNames.length) {
          throw new HttpError(
            409,
            `Could not confirm both attendance tabs in "${destinationName}".`,
          );
        }
        nextAllowedSheets = previousAllowedSheets.filter((allowedName) =>
          !attendanceSheetNames.some((sheetName) =>
            normalizeDashboardCategory(allowedName) ===
              normalizeDashboardCategory(sheetName)
          )
        );
        nextAllowedSheets.push(...validTitles);
      } else {
        nextAllowedSheets = previousAllowedSheets.filter((allowedName) =>
          !attendanceSheetNames.some((sheetName) =>
            normalizeDashboardCategory(allowedName) ===
              normalizeDashboardCategory(sheetName)
          )
        );
      }
      if (
        nextAllowedSheets.length === previousAllowedSheets.length &&
        nextAllowedSheets.every((name, index) =>
          name === previousAllowedSheets[index]
        )
      ) {
        continue;
      }
      if (isSourceAssignment && !nextAllowedSheets.length) {
        const { error } = await adminClient
          .from("user_dashboards")
          .delete()
          .eq("user_id", assignment.user_id)
          .eq("category", assignment.category)
          .eq("spreadsheet_id", assignment.spreadsheet_id);
        if (!error) {
          updatedAssignments.push({
            user_id: assignment.user_id,
            category: assignment.category,
            spreadsheet_id: assignment.spreadsheet_id,
            spreadsheet_name: assignment.spreadsheet_name,
            sheet_name: assignment.sheet_name,
            allowed_sheets: previousAllowedSheets,
            deleted: true,
          });
        }
        if (error) {
          throw new HttpError(
            500,
            "Could not remove the empty MAIN FILE assignment.",
          );
        }
        continue;
      }
      const { error } = await adminClient
        .from("user_dashboards")
        .update({ allowed_sheets: nextAllowedSheets })
        .eq("user_id", assignment.user_id)
        .eq("category", assignment.category)
        .eq("spreadsheet_id", assignment.spreadsheet_id);
      if (error) {
        throw new HttpError(
          500,
          isSourceAssignment
            ? "Could not remove the moved tabs from the MAIN FILE assignment."
            : `Could not enable the attendance tabs for "${destinationName}".`,
        );
      }
      updatedAssignments.push({
        user_id: assignment.user_id,
        category: assignment.category,
        spreadsheet_id: assignment.spreadsheet_id,
        spreadsheet_name: assignment.spreadsheet_name,
        sheet_name: assignment.sheet_name,
        allowed_sheets: previousAllowedSheets,
        deleted: false,
      });
    }

    if (!sourceTabsAlreadyMoved) {
      await googleApi(
        `spreadsheets/${encodeURIComponent(sourceSpreadsheetId)}:batchUpdate`,
        {
          method: "POST",
          body: JSON.stringify({
            requests: sourceSheets.map(({ sheetId }) => ({
              deleteSheet: { sheetId },
            })),
          }),
        },
      );
    }
  } catch (error) {
    const rollbackErrors: string[] = [];
    for (const assignment of updatedAssignments.reverse()) {
      const restore = assignment.deleted
        ? await adminClient.from("user_dashboards").insert({
          user_id: assignment.user_id,
          category: assignment.category,
          spreadsheet_id: assignment.spreadsheet_id,
          spreadsheet_name: assignment.spreadsheet_name,
          sheet_name: assignment.sheet_name,
          allowed_sheets: assignment.allowed_sheets,
        })
        : await adminClient
          .from("user_dashboards")
          .update({ allowed_sheets: assignment.allowed_sheets })
          .eq("user_id", assignment.user_id)
          .eq("category", assignment.category)
          .eq("spreadsheet_id", assignment.spreadsheet_id);
      const rollbackError = restore.error;
      if (rollbackError) {
        rollbackErrors.push(
          `Could not restore a spreadsheet assignment (${rollbackError.message}).`,
        );
      }
    }
    for (const copy of createdCopies.reverse()) {
      try {
        const requests: Array<Record<string, unknown>> = [];
        if (copy.backupSheetId !== undefined && copy.backupTitle) {
          requests.push({
            updateSheetProperties: {
              properties: {
                sheetId: copy.sheetId,
                title: `_MADAM_FAILED_${copy.sheetId}`,
              },
              fields: "title",
            },
          });
          requests.push({
            updateSheetProperties: {
              properties: {
                sheetId: copy.backupSheetId,
                title: copy.sourceTitle,
                hidden: copy.backupWasHidden,
              },
              fields: "title,hidden",
            },
          });
        }
        requests.push({ deleteSheet: { sheetId: copy.sheetId } });
        await googleApi(
          `spreadsheets/${encodeURIComponent(copy.spreadsheetId)}:batchUpdate`,
          {
            method: "POST",
            body: JSON.stringify({ requests }),
          },
        );
      } catch (rollbackError) {
        rollbackErrors.push(
          rollbackError instanceof Error
            ? rollbackError.message
            : "Could not remove a partially copied attendance tab.",
        );
      }
    }
    const originalMessage = error instanceof Error
      ? error.message
      : "Google Sheets migration failed.";
    if (rollbackErrors.length) {
      throw new HttpError(
        500,
        `Migration failed: ${originalMessage} Automatic cleanup was incomplete: ${rollbackErrors.join(" ")}`,
      );
    }
    throw error;
  }

  return {
    movedTabs: attendanceSheetNames,
    destinationSpreadsheets: attendanceDestinationNames,
    alreadyMoved: sourceTabsAlreadyMoved,
    archivedExistingTabs: createdCopies
      .filter((copy) => copy.backupTitle)
      .map((copy) => copy.backupTitle),
  };
}

async function createUser(body: Record<string, unknown>) {
  const username = requiredText(body.username, "Username", 30).toLowerCase();
  if (!usernamePattern.test(username)) {
    throw new HttpError(
      400,
      "Username must be 3–30 characters using letters, numbers, dots, underscores, or hyphens.",
    );
  }
  await ensureUsernameAvailable(username);
  if (
    typeof body.temporaryPassword !== "string" ||
    body.temporaryPassword.length < 6 || body.temporaryPassword.length > 72
  ) {
    throw new HttpError(400, "Temporary passwords must be 6–72 characters.");
  }
  const temporaryPassword = body.temporaryPassword;
  const category = requiredDashboardCategory(body.category, "Dashboard category");
  const allowedSheets = requiredSheetNames(body.sheetNames, body.sheetName);
  const sheetName = allowedSheets[0];
  const spreadsheetId = spreadsheetIdFromInput(
    body.spreadsheetUrl ?? body.spreadsheetId,
  );

  await ensureLeaveMonitoringTab(category, spreadsheetId, allowedSheets);
  const spreadsheetName = await verifySpreadsheetAccess(
    spreadsheetId,
    allowedSheets,
  );

  const { data: created, error: createError } = await adminClient.auth.admin
    .createUser({
      email: authEmail(username),
      password: temporaryPassword,
      email_confirm: true,
      user_metadata: { username },
    });
  if (createError || !created.user) {
    throw new HttpError(
      400,
      createError?.message || "Could not create this account.",
    );
  }

  const { error: profileError } = await adminClient.from("profiles").upsert({
    id: created.user.id,
    username,
    role: "user",
    must_change_password: true,
  });
  if (profileError) {
    const { error: cleanupError } = await adminClient.auth.admin.deleteUser(
      created.user.id,
    );
    if (cleanupError) {
      console.error("Could not remove incomplete user:", cleanupError);
    }
    throw new HttpError(400, profileError.message);
  }

  const { error: challengeError } = await adminClient.from(
    "password_change_challenges",
  ).insert({
    user_id: created.user.id,
    temporary_password_hash: await passwordHash(temporaryPassword),
  });
  if (challengeError) {
    const { error: cleanupError } = await adminClient.auth.admin.deleteUser(
      created.user.id,
    );
    if (cleanupError) {
      console.error("Could not remove incomplete user:", cleanupError);
    }
    throw new HttpError(
      500,
      "Could not set up the required first-login password change.",
    );
  }

  const { error: assignmentError } = await adminClient.from("user_dashboards")
    .insert({
      user_id: created.user.id,
      category,
      spreadsheet_id: spreadsheetId,
      spreadsheet_name: spreadsheetName,
      sheet_name: sheetName,
      allowed_sheets: allowedSheets,
    });
  if (assignmentError) {
    const { error: cleanupError } = await adminClient.auth.admin.deleteUser(
      created.user.id,
    );
    if (cleanupError) {
      console.error("Could not remove incomplete user:", cleanupError);
    }
    throw new HttpError(
      500,
      "The account was created but its dashboard could not be assigned.",
    );
  }

  return {
    id: created.user.id,
    username,
    dashboard: {
      category,
      spreadsheet_id: spreadsheetId,
      spreadsheet_name: spreadsheetName,
      sheet_name: sheetName,
      allowed_sheets: allowedSheets,
    },
  };
}

async function createMasterAdmin(
  body: Record<string, unknown>,
  creatorUserId: string,
) {
  const username = requiredText(body.username, "Username", 30).toLowerCase();
  if (!usernamePattern.test(username)) {
    throw new HttpError(
      400,
      "Username must be 3–30 characters using letters, numbers, dots, underscores, or hyphens.",
    );
  }
  await ensureUsernameAvailable(username);

  const { data: assignments, error: assignmentReadError } = await adminClient
    .from("user_dashboards")
    .select("category, spreadsheet_id, spreadsheet_name, sheet_name, allowed_sheets")
    .eq("user_id", creatorUserId);
  if (assignmentReadError) {
    throw new HttpError(500, "Could not copy the current admin's dashboard assignments.");
  }

  const temporaryPassword = generateTemporaryPassword();
  const { data: created, error: createError } = await adminClient.auth.admin
    .createUser({
      email: authEmail(username),
      password: temporaryPassword,
      email_confirm: true,
      user_metadata: { username },
    });
  if (createError || !created.user) {
    throw new HttpError(
      400,
      createError?.message || "Could not create the master-admin account.",
    );
  }
  const createdUser = created.user;

  const removeIncompleteAccount = async (reason: string) => {
    const { error } = await adminClient.auth.admin.deleteUser(createdUser.id);
    if (error) {
      console.error(`Could not remove incomplete master-admin account after ${reason}:`, error);
    }
  };

  const { error: profileError } = await adminClient.from("profiles").upsert({
    id: createdUser.id,
    username,
    role: "master_admin",
    must_change_password: true,
  });
  if (profileError) {
    await removeIncompleteAccount("profile setup failed");
    throw new HttpError(500, "Could not set up the master-admin profile.");
  }

  const { error: challengeError } = await adminClient
    .from("password_change_challenges")
    .insert({
      user_id: createdUser.id,
      temporary_password_hash: await passwordHash(temporaryPassword),
    });
  if (challengeError) {
    await removeIncompleteAccount("temporary-password setup failed");
    throw new HttpError(
      500,
      "Could not set up the required first-login password change.",
    );
  }

  if (assignments?.length) {
    const { error: assignmentError } = await adminClient
      .from("user_dashboards")
      .insert(assignments.map((assignment) => ({
        ...assignment,
        user_id: createdUser.id,
      })));
    if (assignmentError) {
      await removeIncompleteAccount("dashboard assignment copy failed");
      throw new HttpError(
        500,
        "The master-admin account was not created because its dashboard assignments could not be copied.",
      );
    }
  }

  return {
    id: createdUser.id,
    username,
    temporaryPassword,
    copiedDashboardCount: assignments?.length || 0,
  };
}

async function restorePasswordResetState(
  userId: string,
  mustChangePassword: boolean,
  previousChallenge: { temporary_password_hash: string } | null,
): Promise<boolean> {
  const { error: profileError } = await adminClient
    .from("profiles")
    .update({ must_change_password: mustChangePassword })
    .eq("id", userId);
  const challengeRestore = previousChallenge
    ? await adminClient.from("password_change_challenges").upsert({
      user_id: userId,
      temporary_password_hash: previousChallenge.temporary_password_hash,
    }, { onConflict: "user_id" })
    : await adminClient.from("password_change_challenges").delete().eq(
      "user_id",
      userId,
    );
  if (profileError || challengeRestore.error) {
    console.error("Could not fully roll back a password reset:", {
      profileError,
      challengeError: challengeRestore.error,
    });
    return false;
  }
  return true;
}

async function resetUserPassword(value: unknown) {
  const userId = requiredUserId(value);
  const { data: profile, error: profileError } = await adminClient
    .from("profiles")
    .select("id, username, role, must_change_password")
    .eq("id", userId)
    .maybeSingle();
  if (profileError) {
    throw new HttpError(500, "Could not load the selected account.");
  }
  if (!profile) {
    throw new HttpError(404, "The selected account does not exist.");
  }
  if (profile.role === "master_admin") {
    throw new HttpError(403, "Master-admin passwords cannot be reset here.");
  }

  const { data: previousChallenge, error: challengeReadError } = await adminClient
    .from("password_change_challenges")
    .select("temporary_password_hash")
    .eq("user_id", userId)
    .maybeSingle();
  if (challengeReadError) {
    throw new HttpError(500, "Could not prepare the password reset.");
  }

  const temporaryPassword = generateTemporaryPassword();
  const temporaryPasswordHash = await passwordHash(temporaryPassword);
  const { error: challengeError } = await adminClient
    .from("password_change_challenges")
    .upsert({
      user_id: userId,
      temporary_password_hash: temporaryPasswordHash,
    }, { onConflict: "user_id" });
  if (challengeError) {
    throw new HttpError(500, "Could not prepare the password reset.");
  }

  const { error: profileUpdateError } = await adminClient
    .from("profiles")
    .update({ must_change_password: true })
    .eq("id", userId);
  if (profileUpdateError) {
    const restored = await restorePasswordResetState(
      userId,
      profile.must_change_password,
      previousChallenge,
    );
    if (!restored) {
      throw new HttpError(
        500,
        "Password reset setup failed and could not be fully rolled back. Contact support.",
      );
    }
    throw new HttpError(500, "Could not prepare the password reset.");
  }

  const { error: authUpdateError } = await adminClient.auth.admin
    .updateUserById(userId, { password: temporaryPassword });
  if (authUpdateError) {
    const restored = await restorePasswordResetState(
      userId,
      profile.must_change_password,
      previousChallenge,
    );
    if (!restored) {
      throw new HttpError(
        500,
        "Password reset failed and could not be fully rolled back. Contact support.",
      );
    }
    throw new HttpError(
      500,
      authUpdateError.message || "Could not reset this password.",
    );
  }

  return { username: profile.username, temporaryPassword };
}

async function assignDashboard(body: Record<string, unknown>) {
  const userId = requiredUserId(body.userId);

  const { data: profile, error: profileError } = await adminClient
    .from("profiles")
    .select("id, username")
    .eq("id", userId)
    .maybeSingle();
  if (profileError) throw new HttpError(500, "Could not load the selected account.");
  if (!profile) throw new HttpError(404, "The selected account does not exist.");

  const category = requiredDashboardCategory(body.category, "Dashboard category");
  const { data: existingDashboards, error: existingDashboardsError } =
    await adminClient
      .from("user_dashboards")
      .select("category, spreadsheet_id, sheet_name, allowed_sheets")
      .eq("user_id", userId);
  if (existingDashboardsError) {
    throw new HttpError(500, "Could not check the account's existing dashboards.");
  }
  const matchingCategories = (existingDashboards || []).filter((item) =>
    normalizeDashboardCategory(item.category) ===
      normalizeDashboardCategory(category)
  );
  const supportsMultipleSpreadsheets = [
    "manning",
    "others",
    "attendance",
  ].includes(
    normalizeDashboardCategory(category),
  );
  if (!supportsMultipleSpreadsheets && matchingCategories.length > 1) {
    throw new HttpError(
      409,
      `The account has multiple ${category} assignments. Remove the duplicates before updating this dashboard.`,
    );
  }
  const storedCategory = matchingCategories[0]?.category || category;
  const requestedSheets = requiredSheetNames(body.sheetNames, body.sheetName);
  const spreadsheetId = spreadsheetIdFromInput(
    body.spreadsheetUrl ?? body.spreadsheetId,
  );
  const exactAssignment = matchingCategories.find((item) =>
    item.spreadsheet_id === spreadsheetId
  );
  const existingSheets = exactAssignment
    ? [
      ...(Array.isArray(exactAssignment.allowed_sheets)
        ? exactAssignment.allowed_sheets
        : []),
      exactAssignment.sheet_name,
    ].filter((name): name is string => typeof name === "string" && Boolean(name))
    : [];
  const allowedSheets = [...new Set([...existingSheets, ...requestedSheets])];
  if (allowedSheets.length > 50) {
    throw new HttpError(400, "An assignment can contain up to 50 sheet tabs.");
  }
  const sheetName = exactAssignment?.sheet_name || allowedSheets[0];
  await ensureLeaveMonitoringTab(category, spreadsheetId, requestedSheets);
  const spreadsheetName = await verifySpreadsheetAccess(
    spreadsheetId,
    requestedSheets,
  );
  const replaceTarget = exactAssignment ||
    (!supportsMultipleSpreadsheets ? matchingCategories[0] : undefined);
  const assignmentValues = {
    spreadsheet_id: spreadsheetId,
    spreadsheet_name: spreadsheetName,
    sheet_name: sheetName,
    allowed_sheets: allowedSheets,
  };
  const selection =
    "category, spreadsheet_id, spreadsheet_name, sheet_name, allowed_sheets";
  let dashboard;
  let assignmentError;
  if (replaceTarget) {
    const result = await adminClient
      .from("user_dashboards")
      .update(assignmentValues)
      .eq("user_id", userId)
      .eq("category", replaceTarget.category)
      .eq("spreadsheet_id", replaceTarget.spreadsheet_id)
      .select(selection)
      .single();
    dashboard = result.data;
    assignmentError = result.error;
  } else {
    const result = await adminClient
      .from("user_dashboards")
      .insert({
        user_id: userId,
        category: storedCategory,
        ...assignmentValues,
      })
      .select(selection)
      .single();
    dashboard = result.data;
    assignmentError = result.error;
  }
  if (assignmentError || !dashboard) {
    throw new HttpError(
      assignmentError?.code === "23505" ? 409 : 500,
      assignmentError?.code === "23505"
        ? `That spreadsheet is already assigned under ${category}.`
        : "Could not assign this spreadsheet to the account.",
    );
  }

  return {
    user: { id: profile.id, username: profile.username },
    dashboard,
    replaced: Boolean(replaceTarget),
  };
}

async function assignSilToAccountsWithoutExisting(
  body: Record<string, unknown>,
) {
  const allowedSheets = requiredSheetNames(body.sheetNames, body.sheetName);
  if (allowedSheets.length !== 1 || allowedSheets[0] !== "MASTERLIST 2026*") {
    throw new HttpError(
      400,
      'Bulk SIL assignment only allows the "MASTERLIST 2026*" tab.',
    );
  }
  const spreadsheetId = spreadsheetIdFromInput(
    body.spreadsheetUrl ?? body.spreadsheetId,
  );
  const spreadsheetName = await verifySpreadsheetAccess(
    spreadsheetId,
    allowedSheets,
  );
  if (
    normalizeDashboardCategory(spreadsheetName) !==
      normalizeDashboardCategory("GREAT SOLOMON_MASTERLIST_2026")
  ) {
    throw new HttpError(
      400,
      'Bulk SIL assignment only allows the "GREAT SOLOMON_MASTERLIST_2026" spreadsheet.',
    );
  }

  const users = await listUsers();
  const usersWithoutSil = users.filter((user) =>
    !user.dashboards.some((dashboard) =>
      normalizeDashboardCategory(dashboard.category) === "sil"
    )
  );
  if (!usersWithoutSil.length) {
    return {
      spreadsheetName,
      assignedCount: 0,
      skippedExistingCount: users.length,
    };
  }

  const { data, error } = await adminClient
    .from("user_dashboards")
    .insert(usersWithoutSil.map((user) => ({
      user_id: user.id,
      category: "SIL",
      spreadsheet_id: spreadsheetId,
      spreadsheet_name: spreadsheetName,
      sheet_name: allowedSheets[0],
      allowed_sheets: allowedSheets,
    })))
    .select("user_id");
  if (error) {
    throw new HttpError(
      error.code === "23505" ? 409 : 500,
      error.code === "23505"
        ? "Some accounts received a SIL assignment during this request. Refresh the accounts list and try again."
        : "Could not assign the SIL spreadsheet to all eligible accounts.",
    );
  }

  return {
    spreadsheetName,
    assignedCount: data?.length ?? 0,
    skippedExistingCount: users.length - usersWithoutSil.length,
  };
}

async function unassignDashboard(body: Record<string, unknown>) {
  const userId = requiredUserId(body.userId);
  const category = requiredText(body.category, "Dashboard name", 80);
  const spreadsheetId = spreadsheetIdFromInput(body.spreadsheetId);
  const { data: profile, error: profileError } = await adminClient
    .from("profiles")
    .select("id, username, role")
    .eq("id", userId)
    .maybeSingle();
  if (profileError) throw new HttpError(500, "Could not load the selected account.");
  if (!profile) throw new HttpError(404, "The selected account does not exist.");
  const { data: dashboard, error: deleteError } = await adminClient
    .from("user_dashboards")
    .delete()
    .eq("user_id", userId)
    .eq("category", category)
    .eq("spreadsheet_id", spreadsheetId)
    .select("category, spreadsheet_id, spreadsheet_name")
    .maybeSingle();
  if (deleteError) {
    throw new HttpError(500, "Could not remove the dashboard assignment.");
  }
  if (!dashboard) {
    throw new HttpError(404, "That dashboard assignment was not found.");
  }

  return {
    user: { id: profile.id, username: profile.username },
    dashboard,
  };
}

async function deleteUserAccount(
  value: unknown,
  actingUserId: string,
): Promise<{ id: string; username: string }> {
  const userId = requiredUserId(value);
  if (userId === actingUserId) {
    throw new HttpError(403, "You cannot delete your own account.");
  }

  const { data: profile, error: profileError } = await adminClient
    .from("profiles")
    .select("id, username, role")
    .eq("id", userId)
    .maybeSingle();
  if (profileError) {
    throw new HttpError(500, "Could not load the account to delete.");
  }
  if (!profile) throw new HttpError(404, "The selected account does not exist.");
  if (profile.role === "master_admin") {
    throw new HttpError(403, "Master-admin accounts cannot be deleted here.");
  }

  const { error: deleteError } = await adminClient.auth.admin.deleteUser(userId);
  if (deleteError) {
    console.error("Could not delete user account:", deleteError);
    throw new HttpError(500, "Could not delete the account.");
  }

  return { id: profile.id, username: profile.username };
}

async function updateMasterAdminAccount(
  userId: string,
  body: Record<string, unknown>,
): Promise<{ username: string }> {
  const username = requiredText(body.username, "Username", 30).toLowerCase();
  if (!usernamePattern.test(username)) {
    throw new HttpError(
      400,
      "Username must be 3–30 characters using letters, numbers, dots, underscores, or hyphens.",
    );
  }
  if (
    typeof body.password !== "string" ||
    body.password.length < 6 || body.password.length > 72
  ) {
    throw new HttpError(400, "New passwords must be 6–72 characters.");
  }

  const { data: profile, error: profileError } = await adminClient
    .from("profiles")
    .select("id, username, role")
    .eq("id", userId)
    .maybeSingle();
  if (profileError || !profile) {
    throw new HttpError(500, "Could not load the master-admin account.");
  }
  if (profile.role !== "master_admin") {
    throw new HttpError(403, "Master-admin access is required.");
  }

  const { data: existingProfile, error: existingProfileError } = await adminClient
    .from("profiles")
    .select("id")
    .eq("username", username)
    .neq("id", userId)
    .maybeSingle();
  if (existingProfileError) {
    throw new HttpError(500, "Could not verify that username.");
  }
  if (existingProfile) {
    throw new HttpError(409, "That username is already in use.");
  }

  const usernameChanged = username !== profile.username;
  if (usernameChanged) {
    const { error: profileUpdateError } = await adminClient
      .from("profiles")
      .update({ username })
      .eq("id", userId);
    if (profileUpdateError) {
      throw new HttpError(
        profileUpdateError.code === "23505" ? 409 : 500,
        profileUpdateError.code === "23505"
          ? "That username is already in use."
          : "Could not update the master-admin username.",
      );
    }
  }

  const { error: authUpdateError } = await adminClient.auth.admin
    .updateUserById(userId, {
      email: authEmail(username),
      email_confirm: true,
      password: body.password,
      user_metadata: { username },
    });
  if (authUpdateError) {
    if (usernameChanged) {
      const { error: rollbackError } = await adminClient
        .from("profiles")
        .update({ username: profile.username })
        .eq("id", userId);
      if (rollbackError) {
        console.error(
          "Could not restore the master-admin username after an auth update failed:",
          rollbackError,
        );
        throw new HttpError(
          500,
          "Credential update failed and the username could not be restored. Contact support.",
        );
      }
    }
    throw new HttpError(
      400,
      authUpdateError.message || "Could not update admin credentials.",
    );
  }

  return { username };
}

Deno.serve(async (request: Request) => {
  if (request.method === "OPTIONS") {
    return new Response("ok", { headers: corsHeaders });
  }
  if (request.method !== "POST") {
    return jsonResponse({ error: "Method not allowed." }, 405);
  }

  try {
    const { user } = await requireMasterAdmin(request);
    const body = await readJson(request);
    if (body.action === "list") {
      return jsonResponse({
        users: await listUsers(),
        googleServiceAccountEmail:
          Deno.env.get("GOOGLE_SERVICE_ACCOUNT_EMAIL") || "",
      });
    }
    if (body.action === "create") {
      return jsonResponse({ user: await createUser(body) }, 201);
    }
    if (body.action === "create-master-admin") {
      return jsonResponse(
        await createMasterAdmin(body, user.id),
        201,
      );
    }
    if (body.action === "migrate-attendance-sheets") {
      return jsonResponse(await migrateAttendanceSheets(), 200);
    }
    if (body.action === "reset-password") {
      return jsonResponse(await resetUserPassword(body.userId), 200);
    }
    if (body.action === "assign") {
      return jsonResponse({ assignment: await assignDashboard(body) }, 200);
    }
    if (body.action === "assign-all-sil") {
      return jsonResponse({
        result: await assignSilToAccountsWithoutExisting(body),
      }, 200);
    }
    if (body.action === "unassign") {
      return jsonResponse({ removed: await unassignDashboard(body) }, 200);
    }
    if (body.action === "delete") {
      return jsonResponse({
        deleted: await deleteUserAccount(body.userId, user.id),
      });
    }
    if (body.action === "update-self") {
      return jsonResponse({
        account: await updateMasterAdminAccount(user.id, body),
      });
    }
    throw new HttpError(400, "Unsupported user-management action.");
  } catch (error) {
    return errorResponse(error);
  }
});
