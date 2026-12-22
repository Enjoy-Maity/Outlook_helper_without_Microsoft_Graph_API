(() => {
  "use strict";

  const form = document.getElementById("mailForm");
  const logEl = document.getElementById("log");
  const bridgeEl = document.getElementById("bridgeStatus");
  let bridgeReady = false;
  let helperReady = false;

  function bridgePresent() {
    return document.documentElement.dataset.outlookBridge === "1";
  }

  async function probeLocalHelper() {
    // Probe even when the extension is present: the local helper is the
    // fallback when native messaging is blocked by browser policy or when the
    // native host is not registered. A connection error is caught silently.
    try {
      const signal = typeof AbortSignal !== "undefined" && AbortSignal.timeout ? AbortSignal.timeout(2500) : undefined;
      const resp = await fetch("http://127.0.0.1:8765/health", { signal, cache: "no-store" });
      const data = await resp.json();
      helperReady = !!data.ok;
    } catch (_) {
      helperReady = false;
    }
    renderBridgeStatus();
  }

  function renderBridgeStatus() {
    if (!bridgeEl) return;
    const detected = bridgeReady || bridgePresent();
    if (detected && helperReady) {
      bridgeEl.textContent = "Extension bridge: detected. Local helper: running on 127.0.0.1:8765 (fallback ready).";
      bridgeEl.className = "note ok";
    } else if (detected) {
      bridgeEl.textContent = "Extension bridge: detected - the client channel is available.";
      bridgeEl.className = "note ok";
    } else if (helperReady) {
      bridgeEl.textContent = "Extension bridge: NOT detected, but the local helper is running on 127.0.0.1:8765 - the client channel works through it.";
      bridgeEl.className = "note ok";
    } else {
      bridgeEl.textContent = "Extension bridge: NOT detected and local helper is NOT running on 127.0.0.1:8765 - load the 'Outlook Native Bridge' extension and install/start OutlookHelper.exe.";
      bridgeEl.className = "note err";
    }
  }

  window.addEventListener("message", (event) => {
    if (event.source !== window) return;
    if (event.data && event.data.channel === "outlook-native-bridge-ready") {
      bridgeReady = true;
      renderBridgeStatus();
    }
  });
  window.postMessage({ channel: "outlook-native-bridge-ping" }, "*");
  setTimeout(renderBridgeStatus, 500);
  probeLocalHelper();

  function log(text, cls) {
    const line = document.createElement("div");
    if (cls) line.className = cls;
    line.textContent = text;
    logEl.appendChild(line);
  }

  function fetchWithTimeout(url, options, timeoutMs) {
    const opts = Object.assign({}, options || {});
    if (typeof AbortSignal !== "undefined" && AbortSignal.timeout) {
      opts.signal = AbortSignal.timeout(timeoutMs);
    }
    return fetch(url, opts);
  }

  async function createJob(formData) {
    let resp;
    try {
      resp = await fetchWithTimeout("/api/jobs/", { method: "POST", body: formData }, 60000);
    } catch (err) {
      // A fetch "Failed to fetch" TypeError can mean either the server is
      // unreachable OR the browser could not upload the request body (for
      // example an attachment selected earlier changed/was removed on disk).
      // Check /health to tell the user which one it is.
      let serverOk = false;
      try {
        const health = await fetchWithTimeout("/health", { cache: "no-store" }, 4000);
        serverOk = health.ok;
      } catch (_) {
        serverOk = false;
      }
      const detail = err && err.name === "TimeoutError" ? "timed out" : (err.message || String(err));
      if (serverOk) {
        throw new Error(
          `The browser could not upload the form (${detail}) even though Django is reachable. ` +
          "If an attachment was selected earlier, re-select the file (it may have changed or been moved), then submit again."
        );
      }
      throw new Error(`Django server not reachable (${detail}). Is runserver still running?`);
    }
    const data = await resp.json().catch(() => ({}));
    if (!resp.ok) throw new Error(data.error || "HTTP " + resp.status);
    return data;
  }

  async function reportResult(jobId, ok, response, error) {
    try {
      const resp = await fetch(`/api/jobs/${jobId}/result/`, {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({ ok, response, error }),
      });
      if (!resp.ok) log(`Could not save result for job #${jobId}: HTTP ${resp.status}`, "err");
    } catch (err) {
      // Saving the job status is secondary - never turn a completed run into a failure.
      log(`Could not save result for job #${jobId}: ${err.message || err}`, "err");
    }
  }

  /**
   * Bridge to the browser extension: the extension's content script listens
   * for window.postMessage on this page and forwards the payload to the
   * native host (Outlook COM) via native messaging.
   */
  // COM mailbox searches can be slow, so allow plenty of time (Outlook may also
  // show a security prompt or need to start).
  function sendViaExtension(payload, timeoutMs = 180000) {
    return new Promise((resolve, reject) => {
      const id = (crypto.randomUUID && crypto.randomUUID()) || String(Date.now() + Math.random());
      const onMessage = (event) => {
        const d = event.data;
        if (event.source !== window || !d || d.channel !== "outlook-native-bridge-result" || d.id !== id) return;
        window.removeEventListener("message", onMessage);
        clearTimeout(timer);
        if (d.ok) resolve(d.response);
        else {
          const err = new Error(d.error || "Native host failed");
          // Only true when the bridge/host could not be reached at all; a job
          // error returned by the host must not trigger a helper retry.
          err.bridgeUnavailable = d.bridgeUnavailable === true;
          reject(err);
        }
      };
      const timer = setTimeout(() => {
        window.removeEventListener("message", onMessage);
        const err = new Error("No response from the extension. Is it installed and enabled for this site?");
        err.bridgeUnavailable = true;
        reject(err);
      }, timeoutMs);
      window.addEventListener("message", onMessage);
      window.postMessage({ channel: "outlook-native-bridge", id, payload }, "*");
    });
  }

  // Fallback for machines where browser policy blocks native messaging:
  // the local helper (client_extension/local_helper/helper.py) speaks HTTP.
  async function sendViaLocalHelper(payload) {
    const resp = await fetch("http://127.0.0.1:8765/mail-task", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify(payload),
    });
    const data = await resp.json().catch(() => ({}));
    if (!resp.ok || data.ok === false) throw new Error(data.error || "HTTP " + resp.status);
    return data;
  }

  form.addEventListener("submit", async (event) => {
    event.preventDefault();
    const submitButton = form.querySelector('button[type="submit"]');
    // Ignore double-clicks / extra submits while a submission is in flight.
    if (submitButton && submitButton.disabled) return;
    if (submitButton) submitButton.disabled = true;
    if (window.OutlookHtmlEditor) window.OutlookHtmlEditor.syncToTextarea();
    const formData = new FormData(form);
    const channel = formData.get("channel");

    try {
      if (window.OutlookHtmlEditor) await window.OutlookHtmlEditor.attachInlineImages(formData);
      const { job_id, payload } = await createJob(formData);
      log(`Job #${job_id} created (${channel}).`);
      // The upload is complete; clear the attachment picker so the next
      // submission never re-sends a stale File reference (files changed on disk
      // make the browser fail the upload with "Failed to fetch"). Inline editor
      // images are kept in the editor and extracted again on the next submit.
      const fileInput = form.querySelector('input[name="attachments"]');
      if (fileInput) fileInput.value = "";

      if (channel === "client") {
        let response = null;
        let failure = "";
        const extDetected = bridgeReady || bridgePresent();

        const tryLocalHelper = async () => {
          if (!helperReady) await probeLocalHelper();
          if (!helperReady) {
            return { ok: false, error: "local helper is not running on 127.0.0.1:8765" };
          }
          try {
            return { ok: true, response: await sendViaLocalHelper(payload) };
          } catch (err) {
            return { ok: false, error: err.message || String(err) };
          }
        };

        if (extDetected) {
          try {
            response = await sendViaExtension(payload);
          } catch (err) {
            if (err.bridgeUnavailable) {
              // The extension is loaded but its bridge/native host could not be
              // reached (host not installed, blocked by policy, etc.) - no
              // Outlook action was taken, so fall back to the local helper.
              log(`Extension bridge unavailable: ${err.message} - trying the local helper...`);
              const fb = await tryLocalHelper();
              if (fb.ok) {
                response = fb.response;
              } else {
                failure = `${err.message}; local helper: ${fb.error}`;
              }
            } else {
              // The native host/helper returned a real job error; do not retry.
              failure = err.message;
            }
          }
        } else {
          // No extension on this page (not installed, or the page is served
          // from a non-localhost origin): go straight to the local helper.
          log("Extension bridge not detected - using the local helper on 127.0.0.1:8765...");
          const fb = await tryLocalHelper();
          if (fb.ok) {
            response = fb.response;
          } else {
            failure = `Extension not detected; local helper: ${fb.error}`;
          }
        }
        if (response !== null) {
          log(`Client channel OK: ${JSON.stringify(response)}`, "ok");
          await reportResult(job_id, true, response, null);
        } else {
          log(`Client channel failed: ${failure}`, "err");
          await reportResult(job_id, false, null, failure);
        }
      } else if (channel === "addin") {
        log(`Job #${job_id} queued for the add-in. Open /addin/ inside Outlook and load job #${job_id}.`);
      } else {
        const resp = await fetch(`/api/jobs/${job_id}/send-server/`, { method: "POST" });
        const data = await resp.json().catch(() => ({}));
        if (!resp.ok) throw new Error(data.error || "HTTP " + resp.status);
        log(`Server channel OK: ${data.detail}`, "ok");
      }
    } catch (err) {
      log("Failed: " + (err.message || String(err)), "err");
    } finally {
      if (submitButton) submitButton.disabled = false;
    }
  });
})();
