import { adminClient } from "./auth.ts";
import { HttpError } from "./http.ts";

const sheetsApiRoot = "https://sheets.googleapis.com/v4";
const driveApiRoot = "https://www.googleapis.com/drive/v3";
const readQuotaRetryMs = 60_000;
let cachedToken: { accessToken: string; expiresAt: number } | null = null;

function wait(milliseconds: number): Promise<void> {
  return new Promise((resolve) => setTimeout(resolve, milliseconds));
}

async function acquireSheetsReadPermit(): Promise<void> {
  while (true) {
    const { data, error } = await adminClient.rpc(
      "acquire_google_sheets_read_permit",
    );
    if (error) {
      throw new HttpError(
        503,
        "Google Sheets reads are temporarily unavailable because the request limiter could not be reached.",
      );
    }

    const waitSeconds = Number(data);
    if (!Number.isFinite(waitSeconds) || waitSeconds < 0) {
      throw new HttpError(503, "The Google Sheets read limiter returned an invalid delay.");
    }
    if (waitSeconds === 0) return;

    await wait(
      Math.ceil(waitSeconds * 1000) + Math.floor(Math.random() * 100),
    );
  }
}

function isGoogleReadQuotaError(status: number, message: string): boolean {
  return status === 429 ||
    /(quota|rate.?limit|too many requests|userRateLimitExceeded|rateLimitExceeded)/i
      .test(message);
}

function getQuotaRetryDelay(response: Response): number {
  const retryAfter = response.headers.get("Retry-After");
  if (!retryAfter) return readQuotaRetryMs;

  const seconds = Number(retryAfter);
  if (Number.isFinite(seconds)) {
    return Math.max(1000, Math.min(readQuotaRetryMs, seconds * 1000));
  }

  const retryAt = Date.parse(retryAfter);
  return Number.isFinite(retryAt)
    ? Math.max(1000, Math.min(readQuotaRetryMs, retryAt - Date.now()))
    : readQuotaRetryMs;
}

function base64Url(bytes: Uint8Array): string {
  let binary = "";
  for (const byte of bytes) binary += String.fromCharCode(byte);
  return btoa(binary).replace(/=/g, "").replace(/\+/g, "-").replace(/\//g, "_");
}

function pemToBytes(pem: string): Uint8Array {
  const encoded = pem
    .replace(/-----BEGIN PRIVATE KEY-----/g, "")
    .replace(/-----END PRIVATE KEY-----/g, "")
    .replace(/\s/g, "");
  return Uint8Array.from(atob(encoded), (character) => character.charCodeAt(0));
}

async function getAccessToken(): Promise<string> {
  if (cachedToken && cachedToken.expiresAt > Date.now() + 60_000) {
    return cachedToken.accessToken;
  }

  const serviceAccountEmail = Deno.env.get("GOOGLE_SERVICE_ACCOUNT_EMAIL");
  const privateKeySetting = Deno.env.get("GOOGLE_SERVICE_ACCOUNT_PRIVATE_KEY");
  if (!serviceAccountEmail || !privateKeySetting) {
    throw new HttpError(
      500,
      "Google service-account secrets are not configured.",
    );
  }

  const now = Math.floor(Date.now() / 1000);
  const header = base64Url(
    new TextEncoder().encode(JSON.stringify({ alg: "RS256", typ: "JWT" })),
  );
  const payload = base64Url(new TextEncoder().encode(JSON.stringify({
    iss: serviceAccountEmail,
    scope: [
      "https://www.googleapis.com/auth/spreadsheets",
      "https://www.googleapis.com/auth/drive",
    ].join(" "),
    aud: "https://oauth2.googleapis.com/token",
    iat: now,
    exp: now + 3600,
  })));
  const unsignedAssertion = `${header}.${payload}`;
  const pemBytes = pemToBytes(privateKeySetting.replace(/\\n/g, "\n"));
  const keyData = new ArrayBuffer(pemBytes.byteLength);
  new Uint8Array(keyData).set(pemBytes);
  let privateKey: CryptoKey;
  try {
    privateKey = await crypto.subtle.importKey(
      "pkcs8",
      keyData,
      { name: "RSASSA-PKCS1-v1_5", hash: "SHA-256" },
      false,
      ["sign"],
    );
  } catch {
    throw new HttpError(
      500,
      "The Google service-account private key is invalid.",
    );
  }
  const signature = new Uint8Array(
    await crypto.subtle.sign(
      "RSASSA-PKCS1-v1_5",
      privateKey,
      new TextEncoder().encode(unsignedAssertion),
    ),
  );
  const assertion = `${unsignedAssertion}.${base64Url(signature)}`;
  const form = new URLSearchParams({
    grant_type: "urn:ietf:params:oauth:grant-type:jwt-bearer",
    assertion,
  });
  let response: Response;
  try {
    response = await fetch("https://oauth2.googleapis.com/token", {
      method: "POST",
      headers: { "Content-Type": "application/x-www-form-urlencoded" },
      body: form,
    });
  } catch {
    throw new HttpError(502, "Could not reach Google authorization.");
  }
  const result = await response.json();
  if (!response.ok || typeof result.access_token !== "string") {
    throw new HttpError(
      502,
      "Google could not authorize the configured service account.",
    );
  }

  cachedToken = {
    accessToken: result.access_token,
    expiresAt: Date.now() + Number(result.expires_in || 3600) * 1000,
  };
  return cachedToken.accessToken;
}

export async function googleApi(path: string, init: RequestInit = {}) {
  const accessToken = await getAccessToken();
  const method = (init.method || "GET").toUpperCase();
  const isRead = method === "GET";

  if (isRead) await acquireSheetsReadPermit();

  for (let attempt = 0; attempt < (isRead ? 2 : 1); attempt += 1) {
    let response: Response;
    try {
      response = await fetch(`${sheetsApiRoot}/${path}`, {
        ...init,
        headers: {
          ...(init.headers || {}),
          Authorization: `Bearer ${accessToken}`,
          "Content-Type": "application/json",
        },
      });
    } catch {
      throw new HttpError(502, "Could not reach Google Sheets.");
    }

    const text = await response.text();
    let result: Record<string, unknown> = {};
    if (text) {
      try {
        result = JSON.parse(text);
      } catch {
        throw new HttpError(
          502,
          "Google Sheets returned an unreadable response.",
        );
      }
    }
    if (response.ok) return result;

    const googleError = result.error as { message?: string } | undefined;
    const message = googleError?.message ||
      `Google Sheets request failed (${response.status}).`;
    if (
      isRead && attempt === 0 &&
      isGoogleReadQuotaError(response.status, message)
    ) {
      await wait(getQuotaRetryDelay(response));
      await acquireSheetsReadPermit();
      continue;
    }
    throw new HttpError(502, message);
  }

  throw new HttpError(
    502,
    "Google Sheets read failed after its quota retry.",
  );
}

export async function googleDriveApi(
  path: string,
  init: RequestInit = {},
  accessToken?: string,
) {
  const bearerToken = accessToken || await getAccessToken();
  let response: Response;
  try {
    response = await fetch(`${driveApiRoot}/${path}`, {
      ...init,
      headers: {
        ...(init.headers || {}),
        Authorization: `Bearer ${bearerToken}`,
        "Content-Type": "application/json",
      },
    });
  } catch {
    throw new HttpError(502, "Could not reach Google Drive.");
  }
  const text = await response.text();
  let result: Record<string, unknown> = {};
  if (text) {
    try {
      result = JSON.parse(text);
    } catch {
      throw new HttpError(502, "Google Drive returned an unreadable response.");
    }
  }
  if (!response.ok) {
    const googleError = result.error as { message?: string } | undefined;
    throw new HttpError(
      response.status === 404 ? 404 : 502,
      googleError?.message ||
        `Google Drive request failed (${response.status}).`,
    );
  }
  return result;
}

export function spreadsheetMetadataPath(spreadsheetId: string): string {
  const query = new URLSearchParams({
    fields: "properties(title),sheets.properties(sheetId,title,gridProperties(rowCount,columnCount))",
  });
  return `spreadsheets/${encodeURIComponent(spreadsheetId)}?${query}`;
}
