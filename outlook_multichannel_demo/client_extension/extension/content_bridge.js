/*
 * Content script running on the Django demo page.
 * The page cannot talk to the extension directly, so we bridge with
 * window.postMessage:
 *   page -> { channel: "outlook-native-bridge", id, payload }
 *   we   -> { channel: "outlook-native-bridge-result", id, ok, response, error }
 */
(() => {
  "use strict";

  // Marker readable from the page: proves this content script is running in this tab.
  try {
    document.documentElement.dataset.outlookBridge = "1";
  } catch (_) { /* ignore */ }

  const REQUEST = "outlook-native-bridge";
  const RESULT = "outlook-native-bridge-result";
  const PING = "outlook-native-bridge-ping";
  const READY = "outlook-native-bridge-ready";

  const announce = () => window.postMessage({ channel: READY }, "*");
  announce(); // in case the page is already listening

  window.addEventListener("message", (event) => {
    if (event.source !== window) return;
    const data = event.data;
    if (!data) return;
    if (data.channel === PING) {
      announce();
      return;
    }
    if (data.channel !== REQUEST || !data.id || !data.payload) return;

    const respond = (ok, response, error, bridgeUnavailable) =>
      window.postMessage(
        {
          channel: RESULT,
          id: data.id,
          ok,
          bridgeUnavailable: bridgeUnavailable === true,
          response: response || null,
          error: error || null,
        },
        "*"
      );

    try {
      chrome.runtime.sendMessage({ type: "native", payload: data.payload }, (response) => {
        const lastError = chrome.runtime.lastError;
        // A runtime lastError (native host not registered, blocked by policy,
        // crashed, extension reloaded) means no Outlook job was handed over, so
        // the page may safely retry through the local helper. A response with
        // ok:false came from the native host/background itself (Outlook error,
        // timeout, ...) and must NOT be retried to avoid duplicate actions.
        const bridgeUnavailable = !!lastError || !response;
        respond(
          !lastError && !!response && response.ok !== false,
          response,
          lastError ? lastError.message : (response && response.error) || null,
          bridgeUnavailable
        );
      });
    } catch (err) {
      // Happens when the extension was reloaded/updated while this page stayed open.
      respond(
        false,
        null,
        "Extension context invalidated - reload this page. " + (err && err.message ? err.message : err),
        true
      );
    }
  });
})();
