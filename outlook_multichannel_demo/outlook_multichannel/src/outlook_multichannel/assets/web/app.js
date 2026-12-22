/*
 * Reference front-end logic for the bundled Outlook Multichannel UI page.
 * Uses window.OutlookBridge (outlook-bridge.js) and window.OutlookHtmlEditor
 * (rich-editor.js). All API endpoints are relative to the configurable
 * apiBase, so the same page works against Django, Flask, FastAPI, ...
 */
(() => {
  "use strict";

  const meta = document.querySelector('meta[name="outlook-api-base"]');
  const apiBase = String(window.OUTLOOK_API_BASE || (meta && meta.content) || "/api/outlook").replace(/\/+$/, "");

  const form = document.getElementById("mailForm");
  const logEl = document.getElementById("log");
  const bridgeEl = document.getElementById("bridgeStatus");
  const jobsBody = document.getElementById("jobsBody");
  const tokensList = document.getElementById("tokensList");
  if (!form || !window.OutlookBridge) return;

  const bridge = window.OutlookBridge;
  bridge.configure({ apiBase });

  function log(text, cls) {
    if (!logEl) return;
    const line = document.createElement("div");
    if (cls) line.className = cls;
    line.textContent = text;
    logEl.appendChild(line);
  }

  function renderStatus(state) {
    if (!bridgeEl) return;
    const detected = state && state.extensionDetected;
    const helper = state && state.helperReady;
    if (detected && helper) {
      bridgeEl.textContent = "Extension bridge: detected. Local helper: running on 127.0.0.1:8765 (fallback ready).";
      bridgeEl.className = "note ok";
    } else if (detected) {
      bridgeEl.textContent = "Extension bridge: detected - the client channel is available.";
      bridgeEl.className = "note ok";
    } else if (helper) {
      bridgeEl.textContent =
        "Extension bridge: NOT detected, but the local helper is running on 127.0.0.1:8765 - the client channel works through it.";
      bridgeEl.className = "note ok";
    } else {
      bridgeEl.textContent =
        "Extension bridge: NOT detected and local helper is NOT running on 127.0.0.1:8765 - install/start the Outlook Helper or load the Outlook Native Bridge extension.";
      bridgeEl.className = "note err";
    }
  }

  bridge.onStatus(renderStatus);
  bridge.probeLocalHelper();

  function cell(text) {
    const td = document.createElement("td");
    td.textContent = text == null ? "" : String(text);
    return td;
  }

  async function refreshJobs() {
    if (!jobsBody) return;
    try {
      const jobs = await bridge.refreshJobs(10);
      jobsBody.innerHTML = "";
      if (!jobs.length) {
        const tr = document.createElement("tr");
        const td = document.createElement("td");
        td.colSpan = 6;
        td.textContent = "No jobs yet - submit one above.";
        tr.appendChild(td);
        jobsBody.appendChild(tr);
        return;
      }
      for (const job of jobs) {
        const tr = document.createElement("tr");
        tr.appendChild(cell(job.id));
        tr.appendChild(cell(job.channel));
        tr.appendChild(cell(job.action));
        tr.appendChild(cell(job.subject || "(no subject)"));
        tr.appendChild(cell(job.status + (job.error ? " - " + job.error : "")));
        tr.appendChild(cell((job.detail || "").slice(0, 80)));
        jobsBody.appendChild(tr);
      }
    } catch (err) {
      jobsBody.innerHTML = "";
      const tr = document.createElement("tr");
      const td = document.createElement("td");
      td.colSpan = 6;
      td.textContent = "Could not load jobs: " + (err.message || err);
      tr.appendChild(td);
      jobsBody.appendChild(tr);
    }
  }

  async function refreshTokens() {
    if (!tokensList) return;
    try {
      const resp = await fetch(apiBase + "/oauth/tokens/", { cache: "no-store" });
      const data = await resp.json();
      tokensList.innerHTML = "";
      const tokens = data.tokens || [];
      if (!tokens.length) {
        const li = document.createElement("li");
        li.textContent = "No mailbox connected yet.";
        tokensList.appendChild(li);
        return;
      }
      for (const token of tokens) {
        const li = document.createElement("li");
        li.textContent = `${token.email} - ${token.flow} (updated ${token.updated_at || "unknown"})`;
        tokensList.appendChild(li);
      }
    } catch (_) {
      /* token list is optional */
    }
  }

  form.addEventListener("submit", async (event) => {
    event.preventDefault();
    const submitButton = form.querySelector('button[type="submit"]');
    if (submitButton && submitButton.disabled) return;
    if (submitButton) submitButton.disabled = true;
    if (window.OutlookHtmlEditor) window.OutlookHtmlEditor.syncToTextarea();

    const checked = form.querySelector('input[name="channel"]:checked');
    const channel = checked ? checked.value : "client";

    try {
      const result = await bridge.submitAndRun(form, {
        onLog: log,
        onJobCreated: (jobId) => log(`Job #${jobId} created (${channel}).`),
      });
      if (result.channel === "client") {
        log(`Client channel OK (via ${result.via}): ${JSON.stringify(result.response)}`, "ok");
      }
      const fileInput = form.querySelector('input[name="attachments"]');
      if (fileInput) fileInput.value = "";
      refreshJobs();
    } catch (err) {
      log("Failed: " + (err.message || String(err)), "err");
    } finally {
      if (submitButton) submitButton.disabled = false;
    }
  });

  refreshJobs();
  refreshTokens();
})();
