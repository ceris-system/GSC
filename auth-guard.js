const AUTH_REQUEST_TIMEOUT_MS = 30_000;

function waitForAuthRequest(
  request,
  timeoutMessage,
  timeoutMs = AUTH_REQUEST_TIMEOUT_MS,
) {
  return new Promise((resolve, reject) => {
    const timeoutId = window.setTimeout(
      () => reject(new Error(timeoutMessage)),
      timeoutMs,
    );
    Promise.resolve(request).then(
      (value) => {
        window.clearTimeout(timeoutId);
        resolve(value);
      },
      (error) => {
        window.clearTimeout(timeoutId);
        reject(error);
      },
    );
  });
}

const authLoadingMessage = document.querySelector("#authLoadingMessage");
const authLoadingSignOutButton = document.querySelector(
  "#authLoadingSignOutButton",
);

authLoadingSignOutButton?.addEventListener("click", async () => {
  authLoadingSignOutButton.disabled = true;
  authLoadingMessage.textContent = "Signing out...";
  const client = window.madamSupabase;
  let signOutCompleted = false;

  if (client?.auth?.signOut) {
    try {
      const { error } = await waitForAuthRequest(
        client.auth.signOut({ scope: "local" }),
        "Sign-out request timed out.",
        5_000,
      );
      if (error) throw error;
      signOutCompleted = true;
    } catch (error) {
      console.warn(
        "Supabase sign-out did not complete; clearing the local session.",
        error,
      );
    }
  }

  if (!signOutCompleted) {
    try {
      let storageKey = client?.auth?.storageKey || "";
      if (!storageKey) {
        const configUrl = window.MADAM_SUPABASE_CONFIG?.url;
        const projectRef = configUrl
          ? new URL(configUrl).hostname.split(".")[0]
          : "";
        storageKey = projectRef ? `sb-${projectRef}-auth-token` : "";
      }
      if (!storageKey) {
        throw new Error("The local sign-in session key is unavailable.");
      }
      window.localStorage.removeItem(storageKey);
    } catch (storageError) {
      authLoadingMessage.textContent = storageError instanceof Error
        ? storageError.message
        : String(storageError);
      authLoadingSignOutButton.disabled = false;
      return;
    }
  }

  window.location.replace("./login.html");
});

window.MADAM_AUTH_READY = (async function checkDashboardSession() {
  if (window.MADAM_SUPABASE_ERROR) throw new Error(window.MADAM_SUPABASE_ERROR);
  const client = window.madamSupabase;
  if (!client) throw new Error("Supabase is not configured.");

  const { data: sessionData, error: sessionError } = await waitForAuthRequest(
    client.auth.getSession(),
    "Sign-in check timed out. Check your connection, then reload this page.",
  );
  if (sessionError) throw sessionError;
  const session = sessionData.session;
  if (!session) {
    window.location.replace("./login.html");
    return null;
  }

  const { data: profile, error: profileError } = await waitForAuthRequest(
    client
      .from("profiles")
      .select("id, username, role, must_change_password")
      .eq("id", session.user.id)
      .single(),
    "Account profile check timed out. Check your connection, then reload this page.",
  );
  if (profileError || !profile) throw profileError || new Error("Your account profile could not be loaded.");
  if (profile.must_change_password) {
    window.location.replace("./login.html?change=1");
    return null;
  }
  return { client, user: session.user, profile };
})()
  .then((auth) => {
    if (auth) {
      document.body.classList.remove("auth-pending");
      document.querySelector("#authLoading")?.remove();
    }
    return auth;
  })
  .catch((error) => {
    const loading = document.querySelector("#authLoading");
    if (loading) {
      const message = document.querySelector("#authLoadingMessage");
      if (message) {
        message.textContent =
          error.message || "Could not verify your sign-in. Please refresh and try again.";
      }
      loading.classList.add("auth-error");
    }
    throw error;
  });
