/*
 * R Drive Add-in task pane.
 *
 * In the Compose New Message window this pane shows a drop zone for PDF files.
 * "Generate" attaches the dropped PDFs, writes message text built from their
 * file names, and fills in To/Cc from the client's last invoice email (looked
 * up by the local RDriveHelper).
 * "Save and Send" hands the finished message to RDriveHelper, which saves a
 * copy in R:\{client}\100\INVOICES {year} and sends it through Microsoft Graph.
 */

/* global document, Office, FileReader, console, fetch, setTimeout, clearTimeout, crypto */

// ---------------------------------------------------------------------------
// Settings
// ---------------------------------------------------------------------------

/** The local VB.NET helper (RDriveHelper). */
const HELPER_URL = "http://localhost:5000";

/**
 * Ask RDriveHelper for each dropped file's full path (see resolveFilePath below).
 * Turned off: Save and Send takes the attachments from the message itself, so
 * the paths aren't needed, and the helper has no /resolve endpoint.
 */
const RESOLVE_PATHS_WITH_HELPER = false;

/**
 * Invoice PDF names look like "20260331 MBM 1794-104 648904.pdf":
 * date (yyyymmdd), "MBM", client-matter, invoice number.
 */
const FILE_NAME_PATTERN = /^(\d{4})(\d{2})(\d{2})\s+MBM\s+(\d+)-(\d+)\s+(\d+)$/i;

// ---------------------------------------------------------------------------
// State
// ---------------------------------------------------------------------------

/**
 * Each dropped file:
 * {
 *   id:        unique key (name + size),
 *   name:      file name, e.g. "12345 - Smith - Invoice.pdf",
 *   size:      bytes,
 *   modified:  last-modified time (ms) if the browser supplied it, else null,
 *   blob:      the file contents (File or Blob),
 *   path:      full path such as "R:\\Clients\\12345 - Smith\\Invoice.pdf", or null,
 *   pathState: "pending" | "found" | "unavailable",
 *   attached:  true once Generate has attached it to the message
 * }
 */
const droppedFiles = [];

let isCompose = false;

/** True while Save and Send is running, and for good once the email is sent. */
let isSending = false;
let isSent = false;

/**
 * One ID per message. If "Save and Send" is retried (e.g. after a network
 * hiccup), the helper recognizes the ID and won't send the email twice.
 */
const requestId = newRequestId();

// ---------------------------------------------------------------------------
// Start-up
// ---------------------------------------------------------------------------

Office.onReady((info) => {
  if (info.host !== Office.HostType.Outlook) {
    return;
  }

  const item = Office.context.mailbox.item;
  // addFileAttachmentAsync only exists on items being composed.
  isCompose = !!item && typeof item.addFileAttachmentAsync === "function";

  if (isCompose) {
    initComposePanel();
  }
});

function initComposePanel() {
  document.getElementById("compose-panel").hidden = false;

  const dropZone = document.getElementById("drop-zone");
  const fileInput = document.getElementById("file-input");

  // --- 1. Files dragged from File Explorer / the desktop (HTML5 drag and drop) ---
  let dragDepth = 0;

  // Stop the pane from opening a PDF dropped anywhere outside the zone.
  document.addEventListener("dragover", (e) => e.preventDefault());
  document.addEventListener("drop", (e) => e.preventDefault());

  dropZone.addEventListener("dragenter", (e) => {
    e.preventDefault();
    dragDepth++;
    setDropZoneActive(true);
  });

  dropZone.addEventListener("dragover", (e) => {
    e.preventDefault();
    if (e.dataTransfer) {
      e.dataTransfer.dropEffect = "copy";
    }
  });

  dropZone.addEventListener("dragleave", () => {
    dragDepth = Math.max(0, dragDepth - 1);
    if (dragDepth === 0) {
      setDropZoneActive(false);
    }
  });

  dropZone.addEventListener("drop", (e) => {
    e.preventDefault();
    dragDepth = 0;
    setDropZoneActive(false);
    const files = e.dataTransfer ? Array.from(e.dataTransfer.files) : [];
    addFiles(
      files.map((f) => ({
        name: f.name,
        size: f.size,
        modified: f.lastModified || null,
        blob: f,
      }))
    );
  });

  // --- 2. Files / attachments dragged from inside Outlook (Office.js event) ---
  // In Outlook on the web and new Outlook, items dragged from the Outlook window
  // arrive through this event rather than through HTML5 events.
  if (Office.EventType.DragAndDropEvent) {
    let hideTimer = null;
    Office.context.mailbox.addHandlerAsync(
      Office.EventType.DragAndDropEvent,
      (event) => {
        const data = event.dragAndDropEventData;
        if (data.type === "dragover") {
          setDropZoneActive(true);
          clearTimeout(hideTimer);
          hideTimer = setTimeout(() => setDropZoneActive(false), 400);
        } else if (data.type === "drop") {
          clearTimeout(hideTimer);
          setDropZoneActive(false);
          const files = (data.dataTransfer && data.dataTransfer.files) || [];
          addFiles(
            files.map((f) => ({
              name: f.name,
              size: f.fileContent ? f.fileContent.size : 0,
              modified: null,
              blob: f.fileContent,
            }))
          );
        }
      },
      (result) => {
        if (result.status === Office.AsyncResultStatus.Failed) {
          console.warn("DragAndDropEvent handler not added:", result.error.message);
        }
      }
    );
  }

  // --- 3. Fallback: click / Enter to browse ---
  const openPicker = (e) => {
    // The file input sits inside the drop zone, so its own click bubbles up to
    // here. Let that click through untouched: cancelling it would stop the
    // file picker from opening.
    if (e && e.target === fileInput) return;
    if (e) e.preventDefault();
    fileInput.click();
  };
  // The "browse" link sits inside the zone, so this one handler covers both.
  dropZone.addEventListener("click", openPicker);
  dropZone.addEventListener("keydown", (e) => {
    if (e.key === "Enter" || e.key === " ") openPicker(e);
  });
  fileInput.addEventListener("change", () => {
    const files = Array.from(fileInput.files);
    addFiles(
      files.map((f) => ({
        name: f.name,
        size: f.size,
        modified: f.lastModified || null,
        blob: f,
      }))
    );
    fileInput.value = "";
  });

  document.getElementById("generate-btn").addEventListener("click", generate);
  document.getElementById("clear-btn").addEventListener("click", clearFiles);
  document.getElementById("send-btn").addEventListener("click", saveAndSend);
}

function setDropZoneActive(active) {
  document.getElementById("drop-zone").classList.toggle("drop-zone--active", active);
}

// ---------------------------------------------------------------------------
// File list
// ---------------------------------------------------------------------------

function isPdf(name) {
  return /\.pdf$/i.test(name || "");
}

function addFiles(candidates) {
  const rejected = [];
  let added = 0;

  candidates.forEach((c) => {
    if (!c.blob || !isPdf(c.name)) {
      rejected.push(c.name || "(unnamed)");
      return;
    }
    const id = c.name + "|" + c.size;
    if (droppedFiles.some((f) => f.id === id)) {
      return; // already in the list
    }
    const entry = {
      id,
      name: c.name,
      size: c.size,
      modified: c.modified,
      blob: c.blob,
      path: null,
      pathState: RESOLVE_PATHS_WITH_HELPER ? "pending" : "unavailable",
      attached: false,
    };
    droppedFiles.push(entry);
    added++;

    if (RESOLVE_PATHS_WITH_HELPER) {
      resolveFilePath(entry).then((path) => {
        entry.path = path;
        entry.pathState = path ? "found" : "unavailable";
        renderFileList();
      });
    }
  });

  renderFileList();

  if (rejected.length) {
    setStatus("Only PDF files can be added. Skipped: " + rejected.join(", "), "error");
  } else if (added) {
    setStatus("");
  }
}

function removeFile(id) {
  const i = droppedFiles.findIndex((f) => f.id === id);
  if (i >= 0) droppedFiles.splice(i, 1);
  renderFileList();
}

function clearFiles() {
  droppedFiles.length = 0;
  renderFileList();
  setStatus("");
}

function renderFileList() {
  const list = document.getElementById("file-list");
  list.innerHTML = "";

  droppedFiles.forEach((f) => {
    const li = document.createElement("li");

    const info = document.createElement("div");
    info.className = "file__info";

    const name = document.createElement("div");
    name.className = "file__name";
    name.textContent = f.name;
    info.appendChild(name);

    if (RESOLVE_PATHS_WITH_HELPER) {
      const path = document.createElement("div");
      path.className = "file__path";
      if (f.pathState === "found") {
        path.textContent = f.path;
        path.title = f.path;
      } else if (f.pathState === "pending") {
        path.textContent = "Looking up path…";
        path.classList.add("file__path--missing");
      } else {
        path.textContent = "Path not available";
        path.classList.add("file__path--missing");
      }
      info.appendChild(path);
    }
    li.appendChild(info);

    if (f.attached) {
      const badge = document.createElement("span");
      badge.className = "file__badge";
      badge.textContent = "✓ attached";
      li.appendChild(badge);
    } else {
      const remove = document.createElement("button");
      remove.className = "file__remove";
      remove.title = "Remove";
      remove.setAttribute("aria-label", "Remove " + f.name);
      remove.textContent = "✕";
      remove.addEventListener("click", () => removeFile(f.id));
      li.appendChild(remove);
    }

    list.appendChild(li);
  });

  const pending = droppedFiles.filter((f) => !f.attached).length;
  const anyAttached = droppedFiles.some((f) => f.attached);
  const locked = isSending || isSent;
  document.getElementById("generate-btn").disabled = locked || pending === 0;
  document.getElementById("clear-btn").disabled = locked || droppedFiles.length === 0;
  document.getElementById("send-btn").disabled = locked || !anyAttached;
}

function setStatus(text, kind) {
  const el = document.getElementById("status");
  el.textContent = text;
  el.className = kind ? "status--" + kind : "";
}

// ---------------------------------------------------------------------------
// File paths
// ---------------------------------------------------------------------------

/**
 * The browser engine Outlook add-ins run in never exposes the full path of a
 * dropped file (only its name, size, date and contents). The local helper can
 * find it, so we ask it.
 *
 * Expected helper endpoint (to add to RDriveHelper):
 *   GET {HELPER_URL}/resolve?name=<file name>&size=<bytes>&modified=<ms since 1970, optional>
 *   -> 200 {"path": "R:\\Clients\\12345 - Smith\\Invoices\\12345 - Smith - Invoice.pdf"}
 *   -> 404 if no match
 * The helper searches the R: drive (or a narrower root) for a file with that name
 * and size, and uses the modified time to pick between duplicates.
 *
 * @returns {Promise<string|null>}
 */
async function resolveFilePath(entry) {
  try {
    let url =
      HELPER_URL +
      "/resolve?name=" +
      encodeURIComponent(entry.name) +
      "&size=" +
      encodeURIComponent(entry.size);
    if (entry.modified) {
      url += "&modified=" + encodeURIComponent(entry.modified);
    }
    const response = await fetch(url);
    if (!response.ok) return null;
    const data = await response.json();
    return data && data.path ? data.path : null;
  } catch (error) {
    console.warn("Could not resolve path for " + entry.name + ":", error);
    return null;
  }
}

// ---------------------------------------------------------------------------
// Generate: attach the files and fill in the message text
// ---------------------------------------------------------------------------

/**
 * Pulls the parameters out of an invoice PDF name such as
 * "20260331 MBM 1794-104 648904.pdf".
 * Returns { valid: false, raw } if the name doesn't follow the convention.
 */
function parseFileName(fileName) {
  const base = String(fileName || "")
    .replace(/\.pdf$/i, "")
    .trim();
  const m = FILE_NAME_PATTERN.exec(base);
  if (!m) {
    return { valid: false, raw: base };
  }
  return {
    valid: true,
    year: m[1],
    month: m[2],
    day: m[3],
    date: m[1] + "-" + m[2] + "-" + m[3],
    clientNumber: m[4],
    matterNumber: m[5],
    invoiceNumber: m[6],
    raw: base,
  };
}

/**
 * Client number and year used for the R: folder: always taken from the
 * FIRST dropped PDF. Returns null if that name doesn't follow the convention.
 */
function getMessageInfo() {
  if (!droppedFiles.length) return null;
  const p = parseFileName(droppedFiles[0].name);
  return p.valid ? p : null;
}

/**
 * Builds the HTML inserted at the top of the message body.
 * PLACEHOLDER wording: change it to your template.
 */
function buildMessageHtml(files) {
  const items = files
    .map((f) => {
      const p = parseFileName(f.name);
      const label = p.valid
        ? "Invoice " + p.invoiceNumber + " (" + p.clientNumber + "-" + p.matterNumber + ", dated " + p.date + ")"
        : p.raw;
      return "<li>" + escapeHtml(label) + "</li>";
    })
    .join("");

  return (
    "<p>Hello,</p>" +
    "<p>Please find the following document" +
    (files.length === 1 ? "" : "s") +
    " attached:</p>" +
    "<ul>" +
    items +
    "</ul>" +
    "<p></p>"
  );
}

async function generate() {
  const toAttach = droppedFiles.filter((f) => !f.attached);
  if (!toAttach.length) return;

  if (!Office.context.requirements.isSetSupported("Mailbox", "1.8")) {
    setStatus("This version of Outlook can't attach files from an add-in (needs Mailbox 1.8).", "error");
    return;
  }

  const button = document.getElementById("generate-btn");
  button.disabled = true;

  const item = Office.context.mailbox.item;
  const attachedNow = [];
  const failed = [];

  for (let i = 0; i < toAttach.length; i++) {
    const f = toAttach[i];
    setStatus("Attaching " + (i + 1) + " of " + toAttach.length + ": " + f.name + "…");
    try {
      const base64 = await blobToBase64(f.blob);
      console.log("Attaching " + f.name + ": " + (f.blob ? f.blob.size : "no") + " bytes, " + base64.length + " base64 chars");
      if (!base64) {
        throw new Error("the file came through empty (0 bytes). Try adding it with \"browse\" instead of dragging");
      }
      await officeAsync((cb) => item.addFileAttachmentFromBase64Async(base64, f.name, { isInline: false }, cb));
      f.attached = true;
      attachedNow.push(f);
    } catch (error) {
      console.error("Attach failed for " + f.name, error);
      failed.push(f.name + " (" + (error.message || error) + ")");
    }
    renderFileList();
  }

  if (attachedNow.length) {
    try {
      setStatus("Writing message text…");
      // prependAsync keeps the user's signature and anything already typed.
      await officeAsync((cb) =>
        item.body.prependAsync(buildMessageHtml(attachedNow), { coercionType: Office.CoercionType.Html }, cb)
      );
    } catch (error) {
      failed.push("message text (" + (error.message || error) + ")");
    }
  }

  // Fill in To/Cc from the client's last invoice email.
  let recipientNote = "";
  if (attachedNow.length) {
    try {
      setStatus("Looking up the client's recipients…");
      recipientNote = await fillRecipientsFromLastEmail();
    } catch (error) {
      failed.push("recipients (" + (error.message || error) + ")");
    }
  }

  renderFileList();
  if (failed.length) {
    setStatus("Some steps failed: " + failed.join("; "), "error");
  } else {
    setStatus(
      "Attached " +
        attachedNow.length +
        " file" +
        (attachedNow.length === 1 ? "" : "s") +
        " and added the message text." +
        (recipientNote ? " " + recipientNote : ""),
      "ok"
    );
  }
}

// ---------------------------------------------------------------------------
// Recipients from the client's last invoice email
// ---------------------------------------------------------------------------

/**
 * Asks RDriveHelper for the To/Cc of the most recent email in
 * R:\{client}\100\INVOICES {year} and puts them on this message.
 * Lines the user has already filled in are left alone.
 * @returns {Promise<string>} a short note for the status line
 */
async function fillRecipientsFromLastEmail() {
  const info = getMessageInfo();
  if (!info) {
    return "The first PDF's name doesn't follow the usual format, so recipients weren't filled in.";
  }

  const others = droppedFiles.map((f) => parseFileName(f.name)).filter((p) => p.valid && p.clientNumber !== info.clientNumber);
  const mixedNote = others.length ? " Note: some PDFs are for a different client than the first one." : "";

  const response = await fetchFromHelper(
    "/recipients?client=" + encodeURIComponent(info.clientNumber) + "&year=" + encodeURIComponent(info.year)
  );
  const data = await readJson(response);
  if (!response.ok) {
    throw new Error(data.error || "the helper returned " + response.status);
  }
  if (!data.found) {
    return "No earlier invoice email was found for client " + info.clientNumber + ", so please add the recipients." + mixedNote;
  }

  const item = Office.context.mailbox.item;
  const toEmails = (data.to || []).map((r) => ({ displayName: r.name || r.address, emailAddress: r.address }));
  const ccEmails = (data.cc || []).map((r) => ({ displayName: r.name || r.address, emailAddress: r.address }));

  const [currentTo, currentCc] = await Promise.all([
    officeAsync((cb) => item.to.getAsync(cb)),
    officeAsync((cb) => item.cc.getAsync(cb)),
  ]);

  if (toEmails.length && currentTo.length === 0) {
    await officeAsync((cb) => item.to.setAsync(toEmails, cb));
  }
  if (ccEmails.length && currentCc.length === 0) {
    await officeAsync((cb) => item.cc.setAsync(ccEmails, cb));
  }

  return "Recipients were copied from the email sent " + data.sentOn + "." + mixedNote;
}

// ---------------------------------------------------------------------------
// Save and Send
// ---------------------------------------------------------------------------

/**
 * Collects the message as it is now (including the user's edits) and hands it
 * to RDriveHelper, which saves a copy to the R: drive and sends it through
 * Microsoft Graph. On success the draft is closed and discarded, so it can't
 * be sent a second time from Outlook.
 */
async function saveAndSend() {
  if (isSending || isSent) return;

  const info = getMessageInfo();
  if (!info) {
    setStatus(
      "The first PDF must be named like \"20260331 MBM 1794-104 648904.pdf\" so the email can be saved in the right folder.",
      "error"
    );
    return;
  }
  if (!Office.context.requirements.isSetSupported("Mailbox", "1.8")) {
    setStatus("This version of Outlook can't share attachments with the add-in (needs Mailbox 1.8).", "error");
    return;
  }

  isSending = true;
  renderFileList();

  const item = Office.context.mailbox.item;

  try {
    // --- 1. Collect the message ---
    setStatus("Collecting the message…");
    const [to, cc, bcc, subject, bodyHtml, attachmentList] = await Promise.all([
      officeAsync((cb) => item.to.getAsync(cb)),
      officeAsync((cb) => item.cc.getAsync(cb)),
      officeAsync((cb) => item.bcc.getAsync(cb)),
      officeAsync((cb) => item.subject.getAsync(cb)),
      officeAsync((cb) => item.body.getAsync(Office.CoercionType.Html, cb)),
      officeAsync((cb) => item.getAttachmentsAsync(cb)),
    ]);

    if (!to.length) {
      throw new Error("Add at least one recipient in the To line.");
    }
    if (!String(subject || "").trim()) {
      throw new Error("Add a subject before sending.");
    }

    const attachments = [];
    for (let i = 0; i < attachmentList.length; i++) {
      const a = attachmentList[i];
      setStatus("Reading attachment " + (i + 1) + " of " + attachmentList.length + "…");
      if (a.attachmentType !== Office.MailboxEnums.AttachmentType.File) {
        throw new Error(
          "\"" + a.name + "\" is a cloud or Outlook-item attachment, which Save and Send can't include. Attach it as a file instead."
        );
      }
      const content = await officeAsync((cb) => item.getAttachmentContentAsync(a.id, cb));
      if (content.format !== Office.MailboxEnums.AttachmentContentFormat.Base64) {
        throw new Error("\"" + a.name + "\" couldn't be read.");
      }
      attachments.push({ name: a.name, base64: content.content, isInline: !!a.isInline });
    }

    const toPerson = (r) => ({ name: r.displayName || "", address: r.emailAddress });

    // --- 2. Hand it to the helper ---
    setStatus("Saving and sending…");
    const response = await fetchFromHelper("/send", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({
        requestId,
        client: info.clientNumber,
        year: info.year,
        from: Office.context.mailbox.userProfile.emailAddress,
        to: to.map(toPerson),
        cc: cc.map(toPerson),
        bcc: bcc.map(toPerson),
        subject,
        bodyHtml,
        attachments,
      }),
    });
    const data = await readJson(response);

    if (!response.ok) {
      if (response.status === 409) {
        // Already sent on an earlier attempt.
        isSent = true;
      }
      throw new Error(data.error || "the helper returned " + response.status);
    }

    // --- 3. Sent ---
    isSent = true;

    if (data.warning) {
      // Sent, but the copy couldn't be saved to R:. Leave the window open so
      // the user sees this, and make clear it must not be sent again.
      setStatus(data.warning + " Close this window WITHOUT sending it again.", "error");
      return;
    }

    setStatus("Sent, and saved to " + data.savedTo, "ok");

    if (Office.context.requirements.isSetSupported("Mailbox", "1.14")) {
      await officeAsync((cb) => item.closeAsync({ discardItem: true }, cb));
    } else {
      setStatus("Sent, and saved to " + data.savedTo + ". Close this window without sending it again.", "ok");
    }
  } catch (error) {
    console.error("Save and Send failed", error);
    setStatus(
      (isSent ? "" : "Not sent: ") + (error.message || error),
      "error"
    );
  } finally {
    isSending = false;
    renderFileList();
  }
}

// ---------------------------------------------------------------------------
// Talking to RDriveHelper
// ---------------------------------------------------------------------------

async function fetchFromHelper(path, options) {
  try {
    return await fetch(HELPER_URL + path, options);
  } catch (error) {
    throw new Error("couldn't reach R Drive Helper. Make sure it's running, then try again");
  }
}

/** Reads a JSON response body, or {} if there isn't one. */
async function readJson(response) {
  try {
    return await response.json();
  } catch (error) {
    return {};
  }
}

function newRequestId() {
  if (typeof crypto !== "undefined" && typeof crypto.randomUUID === "function") {
    return crypto.randomUUID();
  }
  return Date.now().toString(36) + "-" + Math.random().toString(36).slice(2) + "-" + Math.random().toString(36).slice(2);
}

// ---------------------------------------------------------------------------
// Helpers
// ---------------------------------------------------------------------------

/** Wraps an Office.js callback-style call in a Promise. */
function officeAsync(call) {
  return new Promise((resolve, reject) => {
    call((result) => {
      if (result.status === Office.AsyncResultStatus.Succeeded) {
        resolve(result.value);
      } else {
        // Include Outlook's diagnostics in the message: "The Exchange server
        // returned an error" alone doesn't say what went wrong.
        const err = result.error || new Error("Office call failed");
        let message = err.message || String(err);
        if (err.code) message += " [code " + err.code + "]";
        if (result.diagnostics) message += " [diagnostics: " + JSON.stringify(result.diagnostics) + "]";
        console.error("Office call failed", err, result.diagnostics);
        const wrapped = new Error(message);
        wrapped.code = err.code;
        reject(wrapped);
      }
    });
  });
}

/** Reads a File/Blob and returns its contents as plain base64 (no data: prefix). */
function blobToBase64(blob) {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onload = () => {
      const s = String(reader.result);
      const comma = s.indexOf(",");
      // An empty file gives "data:" with no comma: return "" rather than junk.
      resolve(comma >= 0 ? s.substring(comma + 1) : "");
    };
    reader.onerror = () => reject(reader.error || new Error("Could not read file"));
    reader.readAsDataURL(blob);
  });
}

function escapeHtml(text) {
  return String(text)
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;");
}

// Exported for testing.
export { parseFileName, buildMessageHtml };
