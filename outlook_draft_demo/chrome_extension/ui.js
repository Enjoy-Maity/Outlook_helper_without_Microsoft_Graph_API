const HOST_NAME = "com.example.outlook_draft_helper";
const statusEl = document.getElementById("status");

/**
 * Send one message to the native host and wait for its single response.
 * Uses sendNativeMessage, which starts the host process for this message.
 */
function sendNative(payload) {
  return new Promise((resolve, reject) => {
    chrome.runtime.sendNativeMessage(HOST_NAME, payload, (response) => {
      if (chrome.runtime.lastError) {
        reject(new Error(chrome.runtime.lastError.message));
        return;
      }
      if (!response) {
        reject(new Error("No response from the native host."));
        return;
      }
      if (response.ok === false) {
        reject(new Error(response.error || "Unknown error from native host."));
        return;
      }
      resolve(response);
    });
  });
}

function show(ok, text) {
  statusEl.className = ok ? "ok" : "err";
  statusEl.textContent = text;
}

document.getElementById("draftForm").addEventListener("submit", async (e) => {
  e.preventDefault();
  statusEl.className = "";
  statusEl.textContent = "Sending to Outlook...";

  const payload = {
    action: "create-draft",
    to: document.getElementById("to").value,
    cc: document.getElementById("cc").value,
    bcc: document.getElementById("bcc").value,
    subject: document.getElementById("subject").value,
    body: document.getElementById("body").value,
    html: false
  };

  try {
    const resp = await sendNative(payload);
    show(true, resp.message || "Draft created. Check Outlook.");
  } catch (err) {
    show(false, "Failed: " + (err.message || String(err)) +
      "  Is the native host installed? Run native_host\\install.ps1 once, then reload this page.");
  }
});

document.getElementById("pingBtn").addEventListener("click", async () => {
  statusEl.className = "";
  statusEl.textContent = "Pinging native host...";
  try {
    const resp = await sendNative({ action: "ping" });
    show(true, "Native host is reachable. " + JSON.stringify(resp));
  } catch (err) {
    show(false, "Failed: " + (err.message || String(err)) +
      "  Install the native host first: native_host\\install.ps1");
  }
});
