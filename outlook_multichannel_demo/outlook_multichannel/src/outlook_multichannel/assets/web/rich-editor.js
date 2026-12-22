/*
 * Rich HTML body editor for Outlook Multichannel client pages.
 *
 * Works with any backend/framework; pair it with outlook-bridge.js and a form
 * that uses the documented element ids (mailForm, body, htmlEditorWrap,
 * richEditor, htmlToolbar, ...).
 *
 * - Plain text mode uses the existing <textarea name="body">.
 * - HTML mode shows a contenteditable editor with formatting, table and image
 *   insertion. "HTML source" toggles the raw HTML textarea.
 * - Local images inserted from a file are kept as data: URIs for editing and
 *   preview. Before the job is POSTed, attachInlineImages() converts every
 *   data:image/... <img> into a multipart "inline_images" file + matching
 *   "inline_image_cids" entry, rewriting the HTML to <img src="cid:...">.
 *   Remote http(s) image URLs are left untouched.
 *
 * Exposes window.OutlookHtmlEditor for index.js.
 */
(() => {
  "use strict";

  const form = document.getElementById("mailForm");
  const textarea = document.getElementById("body");
  const wrap = document.getElementById("htmlEditorWrap");
  const editor = document.getElementById("richEditor");
  const toolbar = document.getElementById("htmlToolbar");
  const toggleSourceBtn = document.getElementById("toggleSourceBtn");
  if (!form || !textarea || !wrap || !editor || !toolbar) return;

  const tableRowsInput = document.getElementById("tableRows");
  const tableColsInput = document.getElementById("tableCols");
  const insertTableBtn = document.getElementById("insertTableBtn");
  const imageUrlInput = document.getElementById("imageUrlInput");
  const insertImageUrlBtn = document.getElementById("insertImageUrlBtn");
  const insertImageFileBtn = document.getElementById("insertImageFileBtn");
  const imageFileInput = document.getElementById("editorImageFile");

  let sourceMode = false;
  let lastMode = "plain";
  let lastRange = null;
  // Remember the rich HTML when the user flips to Plain text so switching back
  // without editing the plain text restores the table/images instead of losing them.
  let savedHtml = "";
  let savedPlain = "";

  const DROP_TAGS = new Set(["script", "iframe", "object", "embed", "link", "meta", "base", "form", "input", "button", "textarea", "select"]);
  const EXT_BY_MIME = {
    "image/jpeg": ".jpg",
    "image/jpg": ".jpg",
    "image/png": ".png",
    "image/gif": ".gif",
    "image/webp": ".webp",
    "image/svg+xml": ".svg",
    "image/bmp": ".bmp",
  };

  function isHtmlMode() {
    const checked = form.querySelector('input[name="body_is_html"]:checked');
    return !!checked && checked.value === "1";
  }

  function escapeHtml(value) {
    return String(value || "")
      .replace(/&/g, "&amp;")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;")
      .replace(/"/g, "&quot;")
      .replace(/'/g, "&#39;");
  }

  function textToHtml(text) {
    return escapeHtml(text).replace(/\r?\n/g, "<br>");
  }

  function sanitizeHtml(html) {
    const doc = new DOMParser().parseFromString(html || "", "text/html");
    const clean = (parent) => {
      for (const child of Array.from(parent.childNodes)) {
        if (child.nodeType !== Node.ELEMENT_NODE) continue;
        const tag = child.tagName.toLowerCase();
        if (DROP_TAGS.has(tag)) {
          child.remove();
          continue;
        }
        for (const attr of Array.from(child.attributes)) {
          const name = attr.name.toLowerCase();
          const value = attr.value || "";
          if (name.startsWith("on")) {
            child.removeAttribute(attr.name);
          } else if ((name === "href" || name === "src" || name === "xlink:href") && /^\s*(javascript|vbscript|data:text\/html)/i.test(value)) {
            child.removeAttribute(attr.name);
          }
        }
        clean(child);
      }
    };
    clean(doc.body);
    return doc.body.innerHTML;
  }

  function updateSourceButton() {
    if (!toggleSourceBtn) return;
    toggleSourceBtn.textContent = sourceMode ? "Rich view" : "HTML source";
    toggleSourceBtn.setAttribute("aria-pressed", sourceMode ? "true" : "false");
  }

  function applyMode(initial) {
    const html = isHtmlMode();
    if (initial) {
      if (html) {
        wrap.hidden = false;
        editor.innerHTML = sanitizeHtml(textarea.value || "");
        textarea.value = editor.innerHTML;
        textarea.style.display = "none";
        lastMode = "html";
      } else {
        wrap.hidden = true;
        textarea.style.display = "";
        lastMode = "plain";
      }
      updateSourceButton();
      return;
    }
    if (html && lastMode !== "html") {
      const plainValue = textarea.value || "";
      const restoreHtml = savedHtml && plainValue === savedPlain;
      wrap.hidden = false;
      sourceMode = false;
      editor.hidden = false;
      editor.innerHTML = restoreHtml ? sanitizeHtml(savedHtml) : textToHtml(plainValue);
      textarea.value = editor.innerHTML;
      textarea.style.display = "none";
      savedHtml = "";
      savedPlain = "";
      lastMode = "html";
      updateSourceButton();
    } else if (!html && lastMode !== "plain") {
      let plainValue;
      if (sourceMode) {
        const doc = new DOMParser().parseFromString(textarea.value || "", "text/html");
        plainValue = (doc.body.innerText || doc.body.textContent || "").replace(/\u00a0/g, " ");
        savedHtml = sanitizeHtml(textarea.value || "");
      } else {
        plainValue = (editor.innerText || editor.textContent || "").replace(/\u00a0/g, " ");
        savedHtml = editor.innerHTML;
      }
      savedPlain = plainValue;
      textarea.value = plainValue;
      wrap.hidden = true;
      sourceMode = false;
      editor.hidden = false;
      textarea.style.display = "";
      lastMode = "plain";
      updateSourceButton();
    }
  }

  function toggleSource() {
    if (!isHtmlMode()) return;
    if (!sourceMode) {
      textarea.value = editor.innerHTML;
      sourceMode = true;
      editor.hidden = true;
      textarea.style.display = "";
    } else {
      sourceMode = false;
      editor.innerHTML = sanitizeHtml(textarea.value || "");
      textarea.value = editor.innerHTML;
      editor.hidden = false;
      textarea.style.display = "none";
    }
    updateSourceButton();
  }

  function rememberSelection() {
    const sel = window.getSelection();
    if (sel && sel.rangeCount && editor.contains(sel.anchorNode)) {
      lastRange = sel.getRangeAt(0).cloneRange();
    }
  }

  function restoreSelection() {
    editor.focus();
    if (!lastRange) return;
    const sel = window.getSelection();
    if (!sel) return;
    sel.removeAllRanges();
    sel.addRange(lastRange);
  }

  function syncTextareaFromEditor() {
    if (isHtmlMode() && !sourceMode) textarea.value = editor.innerHTML;
  }

  function insertHtmlAtCaret(html) {
    if (!isHtmlMode()) return;
    if (sourceMode) {
      const start = textarea.selectionStart != null ? textarea.selectionStart : textarea.value.length;
      const end = textarea.selectionEnd != null ? textarea.selectionEnd : start;
      textarea.value = textarea.value.slice(0, start) + html + textarea.value.slice(end);
      textarea.selectionStart = textarea.selectionEnd = start + html.length;
      return;
    }
    restoreSelection();
    let inserted = false;
    try {
      inserted = document.execCommand("insertHTML", false, html);
    } catch (_) {
      inserted = false;
    }
    if (!inserted) {
      editor.insertAdjacentHTML("beforeend", html);
    }
    rememberSelection();
    syncTextareaFromEditor();
  }

  function runCommand(command, value) {
    if (!isHtmlMode() || sourceMode) return;
    restoreSelection();
    try {
      document.execCommand(command, false, value == null ? null : value);
    } catch (_) { /* ignore unsupported format */ }
    rememberSelection();
    syncTextareaFromEditor();
  }

  function clampInt(value, fallback, low, high) {
    const n = parseInt(value, 10);
    if (!Number.isFinite(n)) return fallback;
    return Math.min(high, Math.max(low, n));
  }

  function insertTable() {
    if (!isHtmlMode()) return;
    const rows = clampInt(tableRowsInput && tableRowsInput.value, 3, 1, 20);
    const cols = clampInt(tableColsInput && tableColsInput.value, 3, 1, 20);
    const cellStyle = "border:1px solid #999;padding:6px;vertical-align:top;";
    let html =
      '<table border="1" cellpadding="6" cellspacing="0" ' +
      'style="border-collapse:collapse;width:100%;font-family:Arial,sans-serif;font-size:13px;">';
    html += "<thead><tr>";
    for (let c = 1; c <= cols; c += 1) {
      html += `<th style="${cellStyle}background-color:#f2f2f2;text-align:left;">Header ${c}</th>`;
    }
    html += "</tr></thead><tbody>";
    for (let r = 1; r < rows; r += 1) {
      html += "<tr>";
      for (let c = 1; c <= cols; c += 1) {
        html += `<td style="${cellStyle}">&nbsp;</td>`;
      }
      html += "</tr>";
    }
    html += "</tbody></table><p><br></p>";
    insertHtmlAtCaret(html);
  }

  function insertImageFromUrl() {
    if (!isHtmlMode()) return;
    const url = (imageUrlInput && imageUrlInput.value ? imageUrlInput.value : "").trim();
    if (!url) {
      if (imageUrlInput) imageUrlInput.focus();
      return;
    }
    if (!/^(https?:\/\/|data:image\/)/i.test(url)) {
      if (imageUrlInput) {
        imageUrlInput.setCustomValidity("Enter an http(s) image URL or a data:image URL.");
        imageUrlInput.reportValidity();
        setTimeout(() => imageUrlInput.setCustomValidity(""), 2500);
      }
      return;
    }
    if (imageUrlInput) {
      imageUrlInput.setCustomValidity("");
      imageUrlInput.value = "";
    }
    insertHtmlAtCaret(`<img src="${escapeHtml(url)}" alt="" style="max-width:100%;height:auto;">`);
  }

  function readFileAsDataUrl(file) {
    return new Promise((resolve, reject) => {
      const reader = new FileReader();
      reader.onload = () => resolve(String(reader.result || ""));
      reader.onerror = () => reject(reader.error || new Error("Could not read image"));
      reader.readAsDataURL(file);
    });
  }

  function insertImageFileObject(file) {
    if (!file || !file.type || !file.type.startsWith("image/")) return;
    return readFileAsDataUrl(file).then((dataUrl) => {
      insertHtmlAtCaret(
        `<img src="${dataUrl}" alt="" data-filename="${escapeHtml(file.name || "inline-image")}" ` +
          'style="max-width:100%;height:auto;">'
      );
    });
  }

  function makeId() {
    if (window.crypto && typeof window.crypto.randomUUID === "function") {
      return window.crypto.randomUUID();
    }
    return `${Date.now()}-${Math.random().toString(16).slice(2)}`;
  }

  function parseDataUrl(src) {
    const match = /^data:([^;,]+)?(;[^,]*)?,([\s\S]*)$/i.exec(src || "");
    if (!match) return null;
    const mime = (match[1] || "image/png").trim().toLowerCase();
    const isBase64 = /;base64/i.test(match[2] || "");
    try {
      if (isBase64) {
        const binary = atob(match[3].replace(/\s+/g, ""));
        const bytes = new Uint8Array(binary.length);
        for (let i = 0; i < binary.length; i += 1) bytes[i] = binary.charCodeAt(i);
        return { mime, bytes };
      }
      return { mime, bytes: new TextEncoder().encode(decodeURIComponent(match[3])) };
    } catch (_) {
      return null;
    }
  }

  function extensionForMime(mime) {
    return EXT_BY_MIME[(mime || "").toLowerCase()] || ".img";
  }

  /**
   * Called by index.js before createJob(): converts data-URI editor images into
   * uploaded inline_images files and rewrites the posted body to cid: refs.
   */
  async function attachInlineImages(formData) {
    if (!isHtmlMode()) return;
    syncTextareaFromEditor();
    const html = textarea.value || "";
    if (!/data:image\//i.test(html)) return;

    const doc = new DOMParser().parseFromString(html, "text/html");
    const images = Array.from(doc.body.querySelectorAll("img"));
    let index = 0;
    for (const img of images) {
      const src = img.getAttribute("src") || "";
      if (!/^data:image\//i.test(src)) continue;
      const parsed = parseDataUrl(src);
      if (!parsed) continue;
      const mime = parsed.mime || "image/png";
      const ext = extensionForMime(mime);
      index += 1;
      let filename = (img.getAttribute("data-filename") || `inline-${index}${ext}`).trim();
      filename = filename.replace(/[\\/:*?"<>|]+/g, "_") || `inline-${index}${ext}`;
      if (!/\.[A-Za-z0-9]+$/.test(filename)) filename += ext;
      const cid = `img-${makeId()}@outlook-demo.local`;
      const blob = new Blob([parsed.bytes], { type: mime });
      let file;
      try {
        file = new File([blob], filename, { type: mime });
      } catch (_) {
        file = blob;
      }
      formData.append("inline_images", file, filename);
      formData.append("inline_image_cids", cid);
      img.setAttribute("src", `cid:${cid}`);
      img.removeAttribute("data-filename");
    }
    if (index > 0) {
      formData.set("body", doc.body.innerHTML);
    }
  }

  function syncToTextarea() {
    syncTextareaFromEditor();
  }

  // --- wiring -----------------------------------------------------------------

  form.querySelectorAll('input[name="body_is_html"]').forEach((radio) => {
    radio.addEventListener("change", () => applyMode(false));
  });

  toolbar.querySelectorAll("button[data-cmd]").forEach((button) => {
    button.addEventListener("mousedown", (event) => event.preventDefault());
    button.addEventListener("click", () => {
      const cmd = button.getAttribute("data-cmd");
      const value = button.getAttribute("data-value");
      runCommand(cmd, value || null);
    });
  });

  toolbar.querySelectorAll("button").forEach((button) => {
    // Toolbar buttons are type="button" already; guard against implicit submits.
    if (!button.getAttribute("type")) button.setAttribute("type", "button");
  });

  if (insertTableBtn) {
    insertTableBtn.addEventListener("mousedown", (event) => event.preventDefault());
    insertTableBtn.addEventListener("click", insertTable);
  }
  if (insertImageUrlBtn) {
    insertImageUrlBtn.addEventListener("mousedown", (event) => event.preventDefault());
    insertImageUrlBtn.addEventListener("click", insertImageFromUrl);
  }
  if (imageUrlInput) {
    imageUrlInput.addEventListener("input", () => imageUrlInput.setCustomValidity(""));
  }
  if (insertImageFileBtn && imageFileInput) {
    insertImageFileBtn.addEventListener("mousedown", (event) => event.preventDefault());
    insertImageFileBtn.addEventListener("click", () => imageFileInput.click());
    imageFileInput.addEventListener("change", async () => {
      const files = Array.from(imageFileInput.files || []);
      imageFileInput.value = "";
      for (const file of files) {
        try {
          await insertImageFileObject(file);
        } catch (_) { /* ignore unreadable image */ }
      }
    });
  }
  if (toggleSourceBtn) {
    toggleSourceBtn.addEventListener("mousedown", (event) => event.preventDefault());
    toggleSourceBtn.addEventListener("click", toggleSource);
  }

  toolbar.addEventListener("keydown", (event) => {
    if (event.key !== "Enter") return;
    const target = event.target;
    if (!target || target.tagName !== "INPUT") return;
    event.preventDefault();
    if (target === imageUrlInput) insertImageFromUrl();
  });

  editor.addEventListener("input", syncTextareaFromEditor);
  editor.addEventListener("keyup", rememberSelection);
  editor.addEventListener("mouseup", rememberSelection);
  editor.addEventListener("focus", rememberSelection);
  document.addEventListener("selectionchange", rememberSelection);

  editor.addEventListener("paste", (event) => {
    const clipboard = event.clipboardData;
    if (!clipboard) return;
    const items = Array.from(clipboard.items || []);
    const imageItem = items.find((item) => item.kind === "file" && item.type && item.type.startsWith("image/"));
    if (imageItem) {
      const file = imageItem.getAsFile();
      if (file) {
        event.preventDefault();
        insertImageFileObject(file).catch(() => {});
        return;
      }
    }
    const html = clipboard.getData("text/html");
    if (html) {
      event.preventDefault();
      insertHtmlAtCaret(sanitizeHtml(html));
      return;
    }
    const text = clipboard.getData("text/plain");
    if (text) {
      event.preventDefault();
      if (sourceMode) {
        insertHtmlAtCaret(escapeHtml(text));
      } else {
        insertHtmlAtCaret(textToHtml(text));
      }
    }
  });

  applyMode(true);

  window.OutlookHtmlEditor = {
    isHtmlMode,
    syncToTextarea,
    attachInlineImages,
  };
})();
