/*
 * Generic Office.js task pane for the "addin" channel.
 * Runs inside Outlook (desktop/web). Reads the API base from
 * <meta name="outlook-api-base"> or window.OUTLOOK_API_BASE (default
 * "/api/outlook"), so it works with Django, Flask, FastAPI, ...
 */
(() => {
  "use strict";

  const meta = document.querySelector('meta[name="outlook-api-base"]');
  const API_BASE = String(window.OUTLOOK_API_BASE || (meta && meta.content) || "/api/outlook").replace(/\/+$/, "");

  const statusEl = document.getElementById("status");
  const payloadView = document.getElementById("payloadView");
  let currentPayload = null;
  let currentJobId = null;

  function setStatus(text, cls) {
    statusEl.className = cls || "";
    statusEl.textContent = text;
  }

  function inOutlook() {
    return typeof Office !== "undefined" && Office.context && Office.context.mailbox && Office.context.mailbox.item;
  }

  // In compose mode item.subject is an object with setAsync; in read mode it is a string.
  function isComposeMode() {
    return inOutlook() && typeof Office.context.mailbox.item.subject === "object";
  }

  Office.onReady((info) => {
    const inside = info && info.host === Office.HostType.Outlook;
    document.getElementById("officeStatus").textContent = inside
      ? "Running inside Outlook. " + (isComposeMode() ? "(compose mode)" : "(read mode)")
      : "Not running inside Outlook - you can still browse jobs here, but compose actions need the add-in task pane.";
    document.getElementById("app").hidden = false;
    updateActionButtons();
    refreshJobs();
  });

  function updateActionButtons() {
    document.getElementById("fillComposeBtn").hidden = !(inOutlook() && isComposeMode());
    document.getElementById("replyBtn").hidden = !(inOutlook() && !isComposeMode());
  }

  async function refreshJobs() {
    const select = document.getElementById("jobSelect");
    select.innerHTML = "";
    try {
      const resp = await fetch(API_BASE + "/addin-jobs/", { cache: "no-store" });
      const data = await resp.json();
      for (const job of data.jobs || []) {
        const opt = document.createElement("option");
        opt.value = job.id;
        opt.textContent = `#${job.id} [${job.status}] ${job.subject || "(no subject)"}`;
        select.appendChild(opt);
      }
      if (!data.jobs || !data.jobs.length) {
        setStatus("No add-in jobs yet - create one with channel 'Add-in (Office.js)'.");
      }
    } catch (err) {
      setStatus("Could not load jobs: " + (err.message || err), "err");
    }
  }

  async function reportResult(jobId, ok, response, error) {
    if (!jobId) return;
    try {
      await fetch(`${API_BASE}/jobs/${jobId}/result/`, {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({ ok, response, error }),
      });
    } catch (_) {
      /* status reporting is best effort */
    }
  }

  document.getElementById("refreshBtn").addEventListener("click", refreshJobs);

  document.getElementById("loadBtn").addEventListener("click", async () => {
    const jobId = Number(document.getElementById("jobSelect").value);
    if (!jobId) return;
    try {
      const resp = await fetch(`${API_BASE}/jobs/${jobId}/payload/`, { cache: "no-store" });
      const data = await resp.json();
      if (!resp.ok) throw new Error(data.error || "HTTP " + resp.status);
      currentPayload = data;
      currentJobId = jobId;
      payloadView.textContent = JSON.stringify(currentPayload, null, 2);
      setStatus(`Job #${jobId} loaded.`);
      updateActionButtons();
    } catch (err) {
      setStatus("Could not load job: " + (err.message || err), "err");
    }
  });

  function setAsync(obj, value, options) {
    return new Promise((resolve, reject) => {
      const callback = (result) => {
        if (result.status === Office.AsyncResultStatus.Succeeded) resolve(result.value);
        else reject(new Error(result.error.message));
      };
      if (options) obj.setAsync(value, options, callback);
      else obj.setAsync(value, callback);
    });
  }

  function plainToHtml(text) {
    return (text || "")
      .replace(/&/g, "&amp;")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;")
      .replace(/\n/g, "<br>");
  }

  function blobToDataUrl(blob) {
    return new Promise((resolve, reject) => {
      const reader = new FileReader();
      reader.onload = () => resolve(String(reader.result || ""));
      reader.onerror = () => reject(reader.error || new Error("Could not read image"));
      reader.readAsDataURL(blob);
    });
  }

  function escapeRegex(text) {
    return text.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
  }

  // Office.js cannot reference server-hosted cid: parts directly, so inline
  // images are fetched and embedded as data URIs in the HTML body. Remote image
  // URLs in the HTML are kept as-is.
  async function htmlWithInlineImages(payload) {
    let html = payload.body || "";
    for (const img of payload.inline_images || []) {
      if (!img.content_id || !img.url) continue;
      try {
        const resp = await fetch(img.url);
        if (!resp.ok) continue;
        const dataUrl = await blobToDataUrl(await resp.blob());
        const pattern = new RegExp("cid:" + escapeRegex(img.content_id), "gi");
        html = html.replace(pattern, dataUrl);
      } catch (_) {
        // Leave the cid reference untouched if the image cannot be fetched.
      }
    }
    return html;
  }

  async function payloadBodyHtml(payload) {
    if (payload.html) return htmlWithInlineImages(payload);
    return plainToHtml(payload.body || "");
  }

  function addAttachment(url, name) {
    return new Promise((resolve, reject) => {
      Office.context.mailbox.item.addFileAttachmentAsync(url, name, (result) => {
        if (result.status === Office.AsyncResultStatus.Succeeded) resolve(result.value);
        else reject(new Error(result.error.message));
      });
    });
  }

  // Compose mode: fill the current message being written (draft or reply).
  document.getElementById("fillComposeBtn").addEventListener("click", async () => {
    if (!currentPayload) return;
    const item = Office.context.mailbox.item;
    try {
      const to = (currentPayload.to || "").split(";").map((s) => s.trim()).filter(Boolean);
      if (to.length) {
        if (item.to && item.to.setAsync) await setAsync(item.to, to);
        else
          for (const addr of to)
            await new Promise((res, rej) =>
              item.to.addAsync(addr, (r) =>
                r.status === "succeeded" ? res() : rej(new Error(r.error.message))
              )
            );
      }
      if (currentPayload.subject) await setAsync(item.subject, currentPayload.subject);
      if (currentPayload.html) {
        const html = await htmlWithInlineImages(currentPayload);
        await setAsync(item.body, html, { coercionType: Office.CoercionType.Html });
      } else {
        await setAsync(item.body, currentPayload.body || "", { coercionType: Office.CoercionType.Text });
      }
      for (const att of currentPayload.attachments || []) {
        if (att.url) await addAttachment(att.url, att.name);
      }
      setStatus("Compose window filled. Review it and click Send in Outlook.", "ok");
      await reportResult(currentJobId, true, { channel: "addin", mode: "compose" }, null);
      refreshJobs();
    } catch (err) {
      setStatus("Failed: " + (err.message || err), "err");
      await reportResult(currentJobId, false, null, err.message || String(err));
      refreshJobs();
    }
  });

  // Read mode: open a reply (or reply-all) form prefilled from the job.
  document.getElementById("replyBtn").addEventListener("click", async () => {
    if (!currentPayload) return;
    try {
      const html = await payloadBodyHtml(currentPayload);
      const item = Office.context.mailbox.item;
      const method = currentPayload.reply_mode === "reply_all" ? "displayReplyAllForm" : "displayReplyForm";
      item[method]({ htmlBody: html }, async (result) => {
        if (result.status === Office.AsyncResultStatus.Succeeded) {
          setStatus("Reply form opened in Outlook.", "ok");
          await reportResult(currentJobId, true, { channel: "addin", mode: "reply" }, null);
          refreshJobs();
        } else {
          setStatus("Failed: " + result.error.message, "err");
          await reportResult(currentJobId, false, null, result.error.message);
          refreshJobs();
        }
      });
    } catch (err) {
      setStatus("Failed: " + (err.message || err), "err");
      await reportResult(currentJobId, false, null, err.message || String(err));
      refreshJobs();
    }
  });
})();
