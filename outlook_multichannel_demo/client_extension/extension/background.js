// Service worker: receives payloads from the content script and forwards them
// to the native host via native messaging (the only way to reach Outlook COM).
const HOST_NAME = "com.example.outlook_draft_helper";

chrome.runtime.onMessage.addListener((message, _sender, sendResponse) => {
  if (!message || message.type !== "native") return false;

  // Safety net: if the native host never answers (e.g. Outlook is stuck), report
  // it instead of leaving the page waiting until its own timeout.
  const timer = setTimeout(() => {
    sendResponse({ ok: false, error: "Native host did not answer within 150 seconds (Outlook is probably stuck)." });
  }, 150000);

  chrome.runtime.sendNativeMessage(HOST_NAME, message.payload, (response) => {
    clearTimeout(timer);
    if (chrome.runtime.lastError) {
      sendResponse({ ok: false, error: chrome.runtime.lastError.message });
      return;
    }
    sendResponse(response);
  });

  return true; // keep the message channel open for the async response
});
