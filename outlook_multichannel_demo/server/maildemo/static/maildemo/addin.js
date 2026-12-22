/*
 * Office.js task pane for the "add-in" channel.
 * Runs inside Outlook (desktop/web). The Django origin is the same as the
 * task pane page, so plain fetch() calls to /api/... work.
 */
(() => {
  "use strict";

  const statusEl = document.getElementById("status");
  const payloadView = document.getElementById("payloadView");
  let currentPayload = null;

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
      const resp = await fetch("/api/addin-jobs/");
      const data = await resp.json();
      for (const job of data.jobs) {
        const opt = document.createElement("option");
        opt.value = job.id;
        opt.textContent = `#${job.id} [${job.status}] ${job.subject || "(no subject)"}`;
        select.appendChild(opt);
      }
      if (!data.jobs.length) setStatus("No add-in jobs yet - create one with channel 'Add-in' on the main page.");
    } catch (err) {
      setStatus("Could not load jobs: " + err.message, "err");
    }
  }

  document.getElementById("refreshBtn").addEventListener("click", refreshJobs);

  document.getElementById("loadBtn").addEventListener("click", async () => {
    const jobId = Number(document.getElementById("jobSelect").value);
    if (!jobId) return;
    try {
      const resp = await fetch(`/api/jobs/${jobId}/payload/`);
      currentPayload = await resp.json();
      payloadView.textContent = JSON.stringify(currentPayload, null, 2);
      setStatus(`Job #${jobId} loaded.`);
      updateActionButtons();
    } catch (err) {
      setStatus("Could not load job: " + err.message, "err");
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

  // Office.js cannot reference Django-hosted cid: parts directly, so inline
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
      const to = (currentPayload.to || "").split(";").map(s => s.trim()).filter(Boolean);
      if (to.length) {
        if (item.to && item.to.setAsync) await setAsync(item.to, to);
        else for (const addr of to) await new Promise((res, rej) => item.to.addAsync(addr, r => r.status === "succeeded" ? res() : rej(new Error(r.error.message))));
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
    } catch (err) {
      setStatus("Failed: " + err.message, "err");
    }
  });

  // Read mode: open a reply (or reply-all) form prefilled from the job.
  document.getElementById("replyBtn").addEventListener("click", async () => {
    if (!currentPayload) return;
    try {
      const html = await payloadBodyHtml(currentPayload);
      const item = Office.context.mailbox.item;
      const method = currentPayload.reply_mode === "reply_all" ? "displayReplyAllForm" : "displayReplyForm";
      item[method]({ htmlBody: html }, (result) => {
        if (result.status === Office.AsyncResultStatus.Succeeded) setStatus("Reply form opened in Outlook.", "ok");
        else setStatus("Failed: " + result.error.message, "err");
      });
    } catch (err) {
      setStatus("Failed: " + err.message, "err");
    }
  });
})();
