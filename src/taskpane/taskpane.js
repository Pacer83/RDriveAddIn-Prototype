/*
 * R Drive Add-in task pane.
 *
 * In the Compose New Message window this pane shows a drop zone for PDF files.
 * Dropped files are listed by name, their full paths are looked up through the
 * local RDriveHelper, and "Generate" attaches them to the message and writes
 * message text built from their file names.
 */

/* global document, Office, FileReader, console, fetch, setTimeout, clearTimeout */

// ---------------------------------------------------------------------------
// Settings
// ---------------------------------------------------------------------------

/** The local VB.NET helper (RDriveHelper). */
const HELPER_URL = "http://localhost:5000";

/**
 * Ask RDriveHelper for each dropped file's full path (see resolveFilePath below).
 * If the helper isn't running or has no /resolve endpoint yet, the file simply
 * shows "Path not available" and everything else still works.
 */
const RESOLVE_PATHS_WITH_HELPER = true;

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
  document.getElementById("generate-btn").disabled = pending === 0;
  document.getElementById("clear-btn").disabled = droppedFiles.length === 0;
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
 * Pulls the parameters out of a PDF file name.
 *
 * PLACEHOLDER: this assumes names like "12345 - Smith - Invoice.pdf".
 * Change it to match your real naming convention.
 */
function parseFileName(fileName) {
  const base = fileName.replace(/\.pdf$/i, "");
  const parts = base.split(/\s+-\s+/);
  return {
    clientNumber: parts[0] || "",
    clientName: parts[1] || "",
    documentType: parts.slice(2).join(" - ") || base,
    raw: base,
  };
}

/**
 * Builds the HTML inserted at the top of the message body.
 * PLACEHOLDER wording: change it to your template.
 */
function buildMessageHtml(files) {
  const items = files
    .map((f) => {
      const p = parseFileName(f.name);
      const label = p.clientName
        ? p.documentType + " for " + p.clientName + (p.clientNumber ? " (" + p.clientNumber + ")" : "")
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

  renderFileList();
  if (failed.length) {
    setStatus("Some steps failed: " + failed.join("; "), "error");
  } else {
    setStatus(
      "Attached " + attachedNow.length + " file" + (attachedNow.length === 1 ? "" : "s") + " and added the message text.",
      "ok"
    );
  }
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
        reject(result.error || new Error("Office call failed"));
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
      resolve(s.substring(s.indexOf(",") + 1));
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
