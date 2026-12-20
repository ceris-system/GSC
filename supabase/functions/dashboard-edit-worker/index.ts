import { adminClient } from "../_shared/auth.ts";
import {
  corsHeaders,
  errorResponse,
  HttpError,
  jsonResponse,
} from "../_shared/http.ts";

type QueueItem = {
  id: string;
  user_id: string;
  action: string;
  category: string;
  spreadsheet_id: string;
  payload: Record<string, unknown>;
  attempts: number;
};

const maxAttempts = 12;
const maxQuotaAttempts = 2;

function isRetryable(status: number, message: string): boolean {
  return status === 429 ||
    /(quota|rate.?limit|too many requests|temporarily unavailable|internal error|backend error|could not reach|deadline exceeded)/i
      .test(message);
}

function isQuotaLimitError(status: number, message: string): boolean {
  return status === 429 ||
    /(quota|rate.?limit|too many requests)/i.test(message);
}

function retryDelaySeconds(attempts: number): number {
  return Math.min(60, 2 ** Math.min(attempts, 6));
}

async function updateQueueItem(
  id: string,
  values: Record<string, unknown>,
): Promise<void> {
  const { error } = await adminClient
    .from("dashboard_edit_queue")
    .update({ ...values, updated_at: new Date().toISOString() })
    .eq("id", id);
  if (error) {
    throw new HttpError(500, "Could not update the queued dashboard edit.");
  }
}

async function claimNextQueueItem(
  workerToken: string,
): Promise<QueueItem | null> {
  const { data, error } = await adminClient.rpc(
    "claim_dashboard_edit_queue_item",
    { worker_token: workerToken },
  );
  if (error) {
    throw new HttpError(500, "Could not claim the next dashboard edit.");
  }
  const item = Array.isArray(data) ? data[0] : null;
  return item && typeof item === "object" ? item as QueueItem : null;
}

async function releaseWorkerLock(workerToken: string): Promise<void> {
  const { error } = await adminClient.rpc(
    "release_dashboard_edit_queue_worker_lock",
    { worker_token: workerToken },
  );
  if (error) {
    throw new HttpError(
      500,
      "Could not release the dashboard edit queue lock.",
    );
  }
}

async function processQueueItem(item: QueueItem): Promise<void> {
  const supabaseUrl = Deno.env.get("SUPABASE_URL");
  const serviceRoleKey = Deno.env.get("SUPABASE_SERVICE_ROLE_KEY");
  if (!supabaseUrl || !serviceRoleKey) {
    throw new HttpError(500, "The dashboard edit worker is not configured.");
  }

  let response: Response;
  try {
    response = await fetch(`${supabaseUrl}/functions/v1/user-sheets`, {
      method: "POST",
      headers: {
        Authorization: `Bearer ${serviceRoleKey}`,
        "Content-Type": "application/json",
        "x-madam-queue-user-id": item.user_id,
        "x-madam-queue-worker": serviceRoleKey,
      },
      body: JSON.stringify({
        ...item.payload,
        action: item.action,
        category: item.category,
        spreadsheetId: item.spreadsheet_id,
      }),
    });
  } catch {
    response = new Response(
      JSON.stringify({ error: "Could not reach the spreadsheet service." }),
      { status: 502 },
    );
  }

  let body: Record<string, unknown> = {};
  const responseText = await response.text();
  if (responseText) {
    try {
      const parsed: unknown = JSON.parse(responseText);
      if (parsed && typeof parsed === "object" && !Array.isArray(parsed)) {
        body = parsed as Record<string, unknown>;
      }
    } catch {
      body = {
        error: "The spreadsheet service returned an unreadable response.",
      };
    }
  }

  if (response.ok && !body.error) {
    await updateQueueItem(item.id, {
      status: "done",
      locked_until: null,
      result: body,
      last_error: null,
      payload: {},
    });
    return;
  }

  const message = typeof body.error === "string"
    ? body.error
    : `The spreadsheet service failed (${response.status}).`;
  const quotaLimitError = isQuotaLimitError(response.status, message);
  const allowedAttempts = quotaLimitError ? maxQuotaAttempts : maxAttempts;
  if (
    item.attempts < allowedAttempts &&
    isRetryable(response.status, message)
  ) {
    await updateQueueItem(item.id, {
      status: "queued",
      locked_until: null,
      next_attempt_at: new Date(
        Date.now() +
          (quotaLimitError ? 60 : retryDelaySeconds(item.attempts)) * 1000,
      ).toISOString(),
      last_error: message,
    });
    return;
  }

  await updateQueueItem(item.id, {
    status: "failed",
    locked_until: null,
    last_error: message,
    payload: {},
  });
}

Deno.serve(async (request: Request) => {
  if (request.method === "OPTIONS") {
    return new Response("ok", { headers: corsHeaders });
  }
  if (request.method !== "POST") {
    return jsonResponse({ error: "Method not allowed." }, 405);
  }

  let workerToken: string | null = null;
  try {
    const serviceRoleKey = Deno.env.get("SUPABASE_SERVICE_ROLE_KEY");
    if (
      !serviceRoleKey ||
      request.headers.get("x-madam-queue-worker") !== serviceRoleKey ||
      request.headers.get("Authorization") !== `Bearer ${serviceRoleKey}`
    ) {
      throw new HttpError(401, "Worker authorization is required.");
    }

    workerToken = crypto.randomUUID();
    let processed = 0;
    const item = await claimNextQueueItem(workerToken);
    if (item) {
      await processQueueItem(item);
      processed = 1;
    }

    await releaseWorkerLock(workerToken);
    return jsonResponse({ processed });
  } catch (error) {
    try {
      if (workerToken) await releaseWorkerLock(workerToken);
    } catch (releaseError) {
      console.error(
        "Could not release the dashboard edit queue lock:",
        releaseError,
      );
    }
    return errorResponse(error);
  }
});
