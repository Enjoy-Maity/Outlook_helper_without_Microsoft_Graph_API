/*
 * Generic browser runtime for the "client" channel (Outlook COM).
 *
 * Works with any web application/backend that implements the Outlook
 * Multichannel API contract (see docs/API.md). It talks to:
 *   1. the "Outlook Native Bridge" browser extension (window.postMessage bridge
 *      -> native messaging -> Outlook COM), and
 *   2. when the extension/native host is unavailable, the local background
 *      helper (OutlookHelper.exe) on http://127.0.0.1:8765.
 *
 * A real job error returned by the native host is never retried through the
 * helper (prevents duplicate drafts/sends). Only an unreachable bridge falls
 * back.
 *
 * Exposes window.OutlookBridge.
 */
(() => {
  "use strict";

  const config = {
    apiBase: "/api/outlook",
    helperUrl: "http://127.0.0.1:8765",
    extensionTimeoutMs: 180000,
    helperProbeTimeoutMs: 2500,
  };

  let bridgeReady = false;
  let helperReady = false;
  const statusListeners = new Set();

  function apiUrl(path) {
    const base = String(config.apiBase || "").replace(/\/+$/, "");
    return base + path;
  }

  function helperUrl(path) {
    const base = String(config.helperUrl || "").replace(/\/+$/, "");
    return base + path;
  }

  function bridgePresent() {
    return document.documentElement.dataset.outlookBridge === "1";
  }

  function getStatus() {
    return { extensionDetected: bridgeReady || bridgePresent(), helperReady };
  }

  function notifyStatus() {
    const snapshot = getStatus();
    statusListeners.forEach((listener) => {
      try {
        listener(snapshot);
      } catch (_) {
        /* listener errors must not break the bridge */
      }
    });
  }

  function onStatus(listener) {
    if (typeof listener !== "function") return () => {};
    statusListeners.add(listener);
    listener(getStatus());
    return () => statusListeners.delete(listener);
  }

  window.addEventListener("message", (event) => {
    if (event.source !== window) return;
    const data = event.data;
    if (data && data.channel === "outlook-native-bridge-ready") {
      bridgeReady = true;
      notifyStatus();
    }
  });

  function announcePing() {
    try {
      window.postMessage({ channel: "outlook-native-bridge-ping" }, "*");
    } catch (_) {
      /* ignore */
    }
  }

  announcePing();
  setTimeout(announcePing, 400);

  async function probeLocalHelper(timeoutMs) {
    try {
      const limit = typeof timeoutMs === "number" ? timeoutMs : config.helperProbeTimeoutMs;
      const signal =
        typeof AbortSignal !== "undefined" && AbortSignal.timeout
          ? AbortSignal.timeout(limit)
          : undefined;
      const resp = await fetch(helperUrl("/health"), { signal, cache: "no-store" });
      const data = await resp.json();
      helperReady = !!data.ok;
    } catch (_) {
      helperReady = false;
    }
    notifyStatus();
    return helperReady;
  }

  function sendViaExtension(payload, timeoutMs) {
    return new Promise((resolve, reject) => {
      const limit = typeof timeoutMs === "number" ? timeoutMs : config.extensionTimeoutMs;
      const id =
        (typeof crypto !== "undefined" && crypto.randomUUID && crypto.randomUUID()) ||
        String(Date.now() + Math.random());
      const onMessage = (event) => {
        const d = event.data;
        if (event.source !== window || !d || d.channel !== "outlook-native-bridge-result" || d.id !== id) return;
        window.removeEventListener("message", onMessage);
        clearTimeout(timer);
        if (d.ok) {
          resolve(d.response);
        } else {
          const err = new Error(d.error || "Native host failed");
          // True only when no Outlook action was taken (host/bridge unreachable).
          err.bridgeUnavailable = d.bridgeUnavailable === true;
          reject(err);
        }
      };
      const timer = setTimeout(() => {
        window.removeEventListener("message", onMessage);
        const err = new Error("No response from the extension. Is it installed and enabled for this site?");
        err.bridgeUnavailable = true;
        reject(err);
      }, limit);
      window.addEventListener("message", onMessage);
      window.postMessage({ channel: "outlook-native-bridge", id, payload }, "*");
    });
  }

  async function sendViaLocalHelper(payload) {
    const resp = await fetch(helperUrl("/mail-task"), {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify(payload),
    });
    const data = await resp.json().catch(() => ({}));
    if (!resp.ok || data.ok === false) throw new Error(data.error || "HTTP " + resp.status);
    return data;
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
      resp = await fetchWithTimeout(apiUrl("/jobs/"), { method: "POST", body: formData }, 60000);
    } catch (err) {
      let serverOk = false;
      try {
        const health = await fetchWithTimeout(apiUrl("/health/"), { cache: "no-store" }, 4000);
        serverOk = health.ok;
      } catch (_) {
        serverOk = false;
      }
      const detail = err && err.name === "TimeoutError" ? "timed out" : err.message || String(err);
      if (serverOk) {
        throw new Error(
          `The browser could not upload the form (${detail}) even though the server is reachable. ` +
            "If an attachment was selected earlier, re-select the file and submit again."
        );
      }
      throw new Error(`Server not reachable (${detail}).`);
    }
    const data = await resp.json().catch(() => ({}));
    if (!resp.ok) throw new Error(data.error || "HTTP " + resp.status);
    return data;
  }

  async function reportResult(jobId, ok, response, error) {
    try {
      const resp = await fetch(apiUrl(`/jobs/${jobId}/result/`), {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({ ok, response, error }),
      });
      return resp.ok;
    } catch (_) {
      return false;
    }
  }

  async function sendServerJob(jobId) {
    const resp = await fetchWithTimeout(apiUrl(`/jobs/${jobId}/send-server/`), { method: "POST" }, 300000);
    const data = await resp.json().catch(() => ({}));
    if (!resp.ok) throw new Error(data.error || "HTTP " + resp.status);
    return data.detail;
  }

  async function refreshJobs(limit) {
    const resp = await fetch(apiUrl(`/jobs/?limit=${encodeURIComponent(limit || 10)}`), { cache: "no-store" });
    const data = await resp.json().catch(() => ({}));
    if (!resp.ok) throw new Error(data.error || "HTTP " + resp.status);
    return data.jobs || [];
  }

  async function executeClientJob(payload, options) {
    const opts = options || {};
    const log = typeof opts.onLog === "function" ? opts.onLog : () => {};
    const detected = bridgeReady || bridgePresent();

    const tryLocalHelper = async () => {
      if (!helperReady) await probeLocalHelper();
      if (!helperReady) {
        return { ok: false, error: `local helper is not running on ${config.helperUrl}` };
      }
      try {
        return { ok: true, response: await sendViaLocalHelper(payload) };
      } catch (err) {
        return { ok: false, error: err.message || String(err) };
      }
    };

    let failure = "";
    if (detected) {
      try {
        const response = await sendViaExtension(payload);
        return { response, via: "extension" };
      } catch (err) {
        if (err.bridgeUnavailable) {
          log(`Extension bridge unavailable: ${err.message} - trying the local helper...`);
          const fb = await tryLocalHelper();
          if (fb.ok) return { response: fb.response, via: "helper" };
          failure = `${err.message}; local helper: ${fb.error}`;
        } else {
          // Host executed the job and reported a real error - never retry.
          failure = err.message || String(err);
        }
      }
    } else {
      log("Extension bridge not detected - using the local helper on 127.0.0.1:8765...");
      const fb = await tryLocalHelper();
      if (fb.ok) return { response: fb.response, via: "helper" };
      failure = `Extension not detected; local helper: ${fb.error}`;
    }
    const error = new Error(failure || "Client channel failed");
    error.helperTried = true;
    throw error;
  }

  async function submitAndRun(form, options) {
    const opts = options || {};
    const log = typeof opts.onLog === "function" ? opts.onLog : () => {};
    const markResult = opts.markResult !== false;

    const formData = new FormData(form);
    const channel = String(formData.get("channel") || "client");

    if (window.OutlookHtmlEditor && typeof window.OutlookHtmlEditor.attachInlineImages === "function") {
      await window.OutlookHtmlEditor.attachInlineImages(formData);
    }
    const created = await createJob(formData);
    const jobId = created.job_id;
    const payload = created.payload;
    if (typeof opts.onJobCreated === "function") opts.onJobCreated(jobId, payload, channel);

    if (channel === "client") {
      try {
        const result = await executeClientJob(payload, { onLog: log });
        if (markResult) {
          const saved = await reportResult(jobId, true, result.response, null);
          if (!saved) log(`Could not save result for job #${jobId}.`, "err");
        }
        return { job_id: jobId, channel, ok: true, response: result.response, via: result.via };
      } catch (err) {
        if (markResult) {
          const saved = await reportResult(jobId, false, null, err.message || String(err));
          if (!saved) log(`Could not save result for job #${jobId}.`, "err");
        }
        throw err;
      }
    }

    if (channel === "addin") {
      log(`Job #${jobId} queued for the add-in. Open the add-in task pane inside Outlook and load job #${jobId}.`);
      return { job_id: jobId, channel, ok: true, queued: true };
    }

    const detail = await sendServerJob(jobId);
    log(`Server channel OK: ${detail}`, "ok");
    return { job_id: jobId, channel, ok: true, detail };
  }

  function configure(options) {
    if (options && typeof options === "object") {
      Object.assign(config, options);
      notifyStatus();
    }
    return Object.assign({}, config);
  }

  window.OutlookBridge = {
    configure,
    getConfig: () => Object.assign({}, config),
    apiUrl,
    helperUrl,
    bridgePresent,
    getStatus,
    onStatus,
    probeLocalHelper,
    sendViaExtension,
    sendViaLocalHelper,
    createJob,
    reportResult,
    sendServerJob,
    refreshJobs,
    executeClientJob,
    submitAndRun,
  };
})();
