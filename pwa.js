const installAppButton = document.querySelector("#installAppButton");
const installHelpDialog = document.querySelector("#installAppHelpDialog");
const installInstructions = document.querySelector("#installAppInstructions");
const installCompleteKey = "madam-pwa-install-complete";
let deferredInstallPrompt = null;

function isStandaloneApp() {
  return window.matchMedia("(display-mode: standalone)").matches ||
    window.navigator.standalone === true;
}

function hasConfirmedInstall() {
  try {
    return localStorage.getItem(installCompleteKey) === "true";
  } catch {
    return false;
  }
}

function setInstallComplete() {
  try {
    localStorage.setItem(installCompleteKey, "true");
  } catch (error) {
    console.error("Could not save the installed-app state.", error);
  }
}

function showInstallButton() {
  if (!installAppButton) return;
  installAppButton.classList.toggle(
    "hidden",
    isStandaloneApp() || hasConfirmedInstall(),
  );
}

function getInstallInstructions() {
  const userAgent = navigator.userAgent.toLowerCase();
  const isAppleMobile = /iphone|ipad|ipod/.test(userAgent) ||
    (navigator.platform === "MacIntel" && navigator.maxTouchPoints > 1);
  if (isAppleMobile) {
    return "Tap Share in your browser, choose Add to Home Screen, then open GSC Apps from the new icon.";
  }
  if (/android/.test(userAgent)) {
    return "Open your browser menu and choose Install app or Add to Home screen.";
  }
  return "In Chrome or Edge, select the install icon in the address bar or choose Install GSC Apps from the browser menu.";
}

function openInstallHelp() {
  if (!installHelpDialog || !installInstructions) return;
  installInstructions.textContent = getInstallInstructions();
  installHelpDialog.showModal();
}

if (installAppButton) {
  showInstallButton();
  window.addEventListener("beforeinstallprompt", (event) => {
    event.preventDefault();
    deferredInstallPrompt = event;
    try {
      localStorage.removeItem(installCompleteKey);
    } catch (error) {
      console.error("Could not update the installed-app state.", error);
    }
    showInstallButton();
  });
  window.addEventListener("appinstalled", () => {
    deferredInstallPrompt = null;
    setInstallComplete();
    showInstallButton();
  });
  installAppButton.addEventListener("click", async () => {
    if (!deferredInstallPrompt) {
      openInstallHelp();
      return;
    }
    const installPrompt = deferredInstallPrompt;
    deferredInstallPrompt = null;
    try {
      await installPrompt.prompt();
      const choice = await installPrompt.userChoice;
      if (choice.outcome === "accepted") {
        setInstallComplete();
        showInstallButton();
      }
    } catch (error) {
      console.error("Could not start the app installation prompt.", error);
      openInstallHelp();
    }
  });
}

document.querySelector("#confirmInstallAppButton")?.addEventListener(
  "click",
  () => {
    setInstallComplete();
    installHelpDialog?.close();
    showInstallButton();
  },
);
document.querySelector("#closeInstallAppHelpButton")?.addEventListener(
  "click",
  () => installHelpDialog?.close(),
);
document.querySelector("#closeInstallAppHelpFooterButton")?.addEventListener(
  "click",
  () => installHelpDialog?.close(),
);

if ("serviceWorker" in navigator && window.isSecureContext) {
  window.addEventListener("load", () => {
    navigator.serviceWorker.register("./service-worker.js", { scope: "./" })
      .catch((error) => {
        console.error("Could not register the MADAM app service worker.", error);
      });
  });
}
