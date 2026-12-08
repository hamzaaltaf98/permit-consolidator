// Permit Details Consolidator — Brand-New Standalone Backend (Code.gs)
// Project 1005312 | Google Drive 30-Day Archive + Email-Gated Colleague Access
const ADMIN_EMAIL = "hamzaaltaf98@gmail.com"; // <-- Replace with your Gmail address
const ARCHIVE_FOLDER_NAME = "Permit_Details_30Day_Archive";
const RETENTION_DAYS = 30;

function getProps() {
  return PropertiesService.getScriptProperties();
}

function getApprovedAccounts() {
  const raw = getProps().getProperty("APPROVED_ACCOUNTS");
  const list = raw ? JSON.parse(raw) : [];
  if (!list.some(a => a.email.toLowerCase() === ADMIN_EMAIL.toLowerCase())) {
    list.unshift({ name: "Hamza (Admin)", email: ADMIN_EMAIL, role: "admin", approvedAt: new Date().toISOString() });
  }
  return list;
}

function getPendingRequests() {
  const raw = getProps().getProperty("PENDING_REQUESTS");
  return raw ? JSON.parse(raw) : [];
}

function getArchiveFolder() {
  const folders = DriveApp.getFoldersByName(ARCHIVE_FOLDER_NAME);
  return folders.hasNext() ? folders.next() : DriveApp.createFolder(ARCHIVE_FOLDER_NAME);
}

function jsonOut(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function doGet(e) {
  const action = (e.parameter.action || "status").toLowerCase();

  if (action === "approve" || action === "reject") {
    const token = e.parameter.token || "";
    const pending = getPendingRequests();
    const idx = pending.findIndex(r => r.token === token);
    if (idx === -1) {
      return HtmlService.createHtmlOutput("<h3>Request not found or already processed.</h3>");
    }
    const req = pending.splice(idx, 1)[0];
    getProps().setProperty("PENDING_REQUESTS", JSON.stringify(pending));

    if (action === "approve") {
      const approved = getApprovedAccounts();
      if (!approved.some(a => a.email.toLowerCase() === req.email.toLowerCase())) {
        approved.push({ name: req.name, email: req.email, role: "colleague", approvedAt: new Date().toISOString() });
        getProps().setProperty("APPROVED_ACCOUNTS", JSON.stringify(approved));
      }
      // Share Archive Folder with approved colleague's Google Drive
      try { getArchiveFolder().addEditor(req.email); } catch (err) {}
      MailApp.sendEmail(
        req.email,
        "Access Approved — Permit Details Consolidator",
        "Hi " + req.name + ",\
\
Your Google account (" + req.email + ") has been approved by " + ADMIN_EMAIL + ". You can now sign in to the Permit Details Consolidator web app directly without requesting access again."
      );
      return HtmlService.createHtmlOutput("<h2>Access Approved!</h2><p>" + req.name + " (" + req.email + ") is now permanently approved and linked to the shared Google Drive archive.</p>");
    } else {
      return HtmlService.createHtmlOutput("<h2>Request Rejected</h2><p>Access request for " + req.email + " was declined.</p>");
    }
  }

  if (action === "state") {
    pruneOldDriveFiles();
    const history = JSON.parse(getProps().getProperty("HISTORY_INDEX") || "[]");
    return jsonOut({
      ok: true,
      adminEmail: ADMIN_EMAIL,
      approvedAccounts: getApprovedAccounts(),
      pendingRequests: getPendingRequests(),
      history: history
    });
  }

  if (action === "download") {
    const fileId = e.parameter.fileId;
    if (!fileId) return jsonOut({ ok: false, error: "Missing fileId" });
    const file = DriveApp.getFileById(fileId);
    return jsonOut({
      ok: true,
      name: file.getName(),
      base64: Utilities.base64Encode(file.getBlob().getBytes())
    });
  }

  return jsonOut({ ok: true, service: "Permit Details Consolidator API" });
}

function doPost(e) {
  const payload = JSON.parse(e.postData.contents || "{}");
  const action = payload.action;

  if (action === "requestAccess") {
    const email = (payload.email || "").trim().toLowerCase();
    const name = (payload.name || "").trim();
    if (!email || !name) return jsonOut({ ok: false, error: "Name and email required" });

    const approved = getApprovedAccounts();
    if (approved.some(a => a.email.toLowerCase() === email)) {
      return jsonOut({ ok: true, status: "already_approved", approvedAccounts: approved });
    }

    const pending = getPendingRequests().filter(r => r.email.toLowerCase() !== email);
    const token = Utilities.getUuid();
    pending.push({ name: name, email: email, token: token, requestedAt: new Date().toISOString() });
    getProps().setProperty("PENDING_REQUESTS", JSON.stringify(pending));

    const baseUrl = ScriptApp.getService().getUrl();
    const approveUrl = baseUrl + "?action=approve&token=" + encodeURIComponent(token);
    const rejectUrl = baseUrl + "?action=reject&token=" + encodeURIComponent(token);

    MailApp.sendEmail({
      to: ADMIN_EMAIL,
      subject: "[Approval Needed] Colleague Access Request — Permit Consolidator",
      htmlBody: "<p><strong>" + name + "</strong> (" + email + ") requested access to your <strong>Permit Details Consolidator</strong> web app and shared Google Drive archive.</p>" +
                "<p><a href='" + approveUrl + "' style='background:#16a34a;color:#fff;padding:10px 18px;border-radius:6px;text-decoration:none;font-weight:bold;'>Approve Permanently</a> &nbsp; " +
                "<a href='" + rejectUrl + "' style='background:#dc2626;color:#fff;padding:10px 18px;border-radius:6px;text-decoration:none;font-weight:bold;'>Reject</a></p>"
    });

    return jsonOut({ ok: true, status: "pending", pendingRequests: pending });
  }

  if (action === "approveInApp" || action === "revokeAccount") {
    const actor = (payload.actorEmail || "").toLowerCase();
    if (actor !== ADMIN_EMAIL.toLowerCase()) return jsonOut({ ok: false, error: "Admin only" });
    const targetEmail = (payload.targetEmail || "").toLowerCase();
    let approved = getApprovedAccounts();
    let pending = getPendingRequests();

    if (action === "approveInApp") {
      const found = pending.find(r => r.email.toLowerCase() === targetEmail);
      pending = pending.filter(r => r.email.toLowerCase() !== targetEmail);
      if (found && !approved.some(a => a.email.toLowerCase() === targetEmail)) {
        approved.push({ name: found.name, email: found.email, role: "colleague", approvedAt: new Date().toISOString() });
        try { getArchiveFolder().addEditor(found.email); } catch (err) {}
      }
    } else if (targetEmail !== ADMIN_EMAIL.toLowerCase()) {
      approved = approved.filter(a => a.email.toLowerCase() !== targetEmail);
      try { getArchiveFolder().removeEditor(targetEmail); } catch (err) {}
    }

    getProps().setProperty("APPROVED_ACCOUNTS", JSON.stringify(approved));
    getProps().setProperty("PENDING_REQUESTS", JSON.stringify(pending));
    return jsonOut({ ok: true, approvedAccounts: approved, pendingRequests: pending });
  }

  if (action === "saveRun") {
    const actor = (payload.actorEmail || "").toLowerCase();
    const approved = getApprovedAccounts();
    if (!approved.some(a => a.email.toLowerCase() === actor)) {
      return jsonOut({ ok: false, error: "Unauthorized account" });
    }
    const folder = getArchiveFolder();
    const dateFolder = folder.createFolder(payload.dateStr + "_" + new Date().getTime());

    const masterBlob = Utilities.newBlob(
      Utilities.base64Decode(payload.masterFile.base64),
      "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
      payload.masterFile.name
    );
    const savedMaster = dateFolder.createFile(masterBlob);

    const savedSubs = (payload.subFiles || []).map(sf => {
      const b = Utilities.newBlob(
        Utilities.base64Decode(sf.base64),
        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        sf.name
      );
      const f = dateFolder.createFile(b);
      return { slot: sf.slot, name: sf.name, fileId: f.getId() };
    });

    let history = JSON.parse(getProps().getProperty("HISTORY_INDEX") || "[]");
    history = history.filter(h => h.dateStr !== payload.dateStr);
    history.unshift({
      id: payload.id,
      dateStr: payload.dateStr,
      createdAt: new Date().toISOString(),
      createdBy: actor,
      permitCount: payload.permitCount,
      totalWorkers: payload.totalWorkers,
      warningsCount: payload.warningsCount,
      folderId: dateFolder.getId(),
      masterFile: { name: payload.masterFile.name, fileId: savedMaster.getId() },
      subFiles: savedSubs
    });
    getProps().setProperty("HISTORY_INDEX", JSON.stringify(history));
    pruneOldDriveFiles();
    return jsonOut({ ok: true, history: JSON.parse(getProps().getProperty("HISTORY_INDEX") || "[]") });
  }

  return jsonOut({ ok: false, error: "Unknown action" });
}

function pruneOldDriveFiles() {
  const cutoff = Date.now() - RETENTION_DAYS * 86400000;
  const raw = getProps().getProperty("HISTORY_INDEX");
  if (!raw) return;
  const history = JSON.parse(raw);
  const kept = [];
  history.forEach(item => {
    const ts = new Date(item.createdAt).getTime();
    if (ts >= cutoff) {
      kept.push(item);
    } else if (item.folderId) {
      try { DriveApp.getFolderById(item.folderId).setTrashed(true); } catch (err) {}
    }
  });
  getProps().setProperty("HISTORY_INDEX", JSON.stringify(kept));
}