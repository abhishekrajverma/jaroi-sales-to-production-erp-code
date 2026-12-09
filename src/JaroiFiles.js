/**
 * JaroiFiles.gs
 * Paste this file into your Inventory & Purchase app and your Production app (Apps Script → + → Script → name it JaroiFiles).
 *
 * Every file these apps save goes into the SAME Google Drive store as the Jaroi Task Manager ("TaskFlow Files"):
 *   TaskFlow Files / Inventory & Purchase / ...      (from the Inventory & Purchase app)
 *   TaskFlow Files / Production / ...                (from the Production app)
 * So the files also show in the Task Manager's Files tab (with the access the Super Admin set there),
 * and every upload / download is counted in Files → Overview.
 *
 * All three apps run under the same Gmail, so nothing needs to be shared or signed in.
 * Fill in the 3 values below (Task Manager → Users → File access → "Connect your other apps" shows them,
 * or use its "Download JaroiFiles.gs" button, which fills them in for you).
 */
var JF = {
  ROOT_ID: "1kpQ8Ur61ZhUWCBPphLkhOhmzZ14rIw_-", // the "TaskFlow Files" folder
  APP: "Inventory & Purchase", // 'Inventory & Purchase' or 'Production'
  LOG_SHEET_ID: "1gpeV05QP6kCAxXkVNWfgT4Rf_KELdXVzF7oqvj_L7-I", // the Task Manager sheet (uploads/downloads go to its "File Activity" tab)
  MAX_MB: 40, // largest file these apps accept through google.script.run
};

/** The folder for a path inside this app, made if missing. jfFolder('WO-1234/Drawings') → TaskFlow Files / Inventory & Purchase / WO-1234 / Drawings */
function jfFolder(path) {
  var f = jfAppRoot_();
  String(path || "")
    .split("/")
    .map(function (p) {
      return jfClean_(p);
    })
    .filter(String)
    .forEach(function (p) {
      var it = f.getFoldersByName(p);
      f = it.hasNext() ? it.next() : f.createFolder(p);
    });
  return f;
}

/** Saves a file (a Blob) into a path. Returns { id, name, size, url }. */
function jfSave(path, blob, user) {
  var bytes = blob.getBytes();
  if (bytes.length > JF.MAX_MB * 1048576)
    throw new Error("File is too large (max " + JF.MAX_MB + " MB).");
  var file = jfFolder(path).createFile(blob);
  jfLog_(
    "Upload",
    user,
    file.getName(),
    bytes.length,
    JF.APP + (path ? " / " + path : ""),
    file.getId(),
  );
  return {
    id: file.getId(),
    name: file.getName(),
    size: bytes.length,
    url: file.getUrl(),
  };
}

/** For web pages: google.script.run.jfSaveBase64('WO-1234', name, mimeType, base64, userName) */
function jfSaveBase64(path, name, mime, b64, user) {
  name = jfClean_(name);
  if (!name) throw new Error("File has no name.");
  return jfSave(
    path,
    Utilities.newBlob(
      Utilities.base64Decode(String(b64 || "")),
      mime || "application/octet-stream",
      name,
    ),
    user,
  );
}

/** Files and folders inside a path (newest first). */
function jfList(path) {
  var f = jfFolder(path),
    out = [],
    it = f.getFolders();
  while (it.hasNext()) {
    var d = it.next();
    out.push({
      id: d.getId(),
      name: d.getName(),
      folder: true,
      updated: d.getLastUpdated().toISOString(),
    });
  }
  it = f.getFiles();
  while (it.hasNext()) {
    var x = it.next();
    out.push({
      id: x.getId(),
      name: x.getName(),
      folder: false,
      size: x.getSize(),
      mime: x.getMimeType(),
      updated: x.getLastUpdated().toISOString(),
    });
  }
  return out.sort(function (a, b) {
    return a.folder !== b.folder
      ? a.folder
        ? -1
        : 1
      : a.updated < b.updated
        ? 1
        : -1;
  });
}

/** Finds files by name anywhere in this app's folders. */
function jfFind(text) {
  var q = String(text || "")
    .replace(/'/g, "")
    .trim();
  if (!q) return [];
  var out = [],
    it = DriveApp.searchFiles("title contains '" + q + "' and trashed = false");
  while (it.hasNext() && out.length < 100) {
    var x = it.next();
    if (jfInside_(x))
      out.push({
        id: x.getId(),
        name: x.getName(),
        size: x.getSize(),
        mime: x.getMimeType(),
        updated: x.getLastUpdated().toISOString(),
      });
  }
  return out;
}

/** For downloads in your web page: returns { name, mime, data (base64) }. Only files inside TaskFlow Files can be read. */
function jfGet(fileId, user) {
  var x = DriveApp.getFileById(String(fileId));
  if (!jfInside_(x))
    throw new Error("This file is not in the shared Jaroi files.");
  if (x.getSize() > JF.MAX_MB * 1048576)
    throw new Error(
      "This file is too large to open here. Use the Task Manager's Files tab.",
    );
  var b = x.getBlob();
  jfLog_("Download", user, x.getName(), x.getSize(), JF.APP, x.getId());
  return {
    name: x.getName(),
    mime: b.getContentType(),
    data: Utilities.base64Encode(b.getBytes()),
  };
}

/** Quick check from the Apps Script editor: run jfTest() once. It makes "TaskFlow Files / <APP> / _test" and a small text file. */
function jfTest() {
  var r = jfSave(
    "_test",
    Utilities.newBlob(
      "Jaroi shared files work. " + new Date(),
      "text/plain",
      "hello.txt",
    ),
    "Setup test",
  );
  Logger.log("Saved: " + r.name + " → " + r.url);
}

/* ---------- helpers ---------- */
function jfAppRoot_() {
  var root = DriveApp.getFolderById(JF.ROOT_ID),
    it = root.getFoldersByName(JF.APP);
  return it.hasNext() ? it.next() : root.createFolder(JF.APP);
}
function jfInside_(file) {
  var seen = 0,
    ps = file.getParents();
  while (ps.hasNext() && seen++ < 20) {
    var p = ps.next();
    for (var i = 0; i < 15 && p; i++) {
      if (p.getId() === JF.ROOT_ID) return true;
      var up = p.getParents();
      p = up.hasNext() ? up.next() : null;
    }
  }
  return false;
}
function jfClean_(s) {
  return String(s || "")
    .replace(/[\\/:*?"<>|]/g, "_")
    .replace(/\s+/g, " ")
    .trim()
    .slice(0, 150);
}
/** Same columns as the Task Manager's "File Activity" sheet. Never stops the save if the log can't be written. */
function jfLog_(action, user, name, bytes, where, id) {
  if (!JF.LOG_SHEET_ID || /^PASTE/.test(JF.LOG_SHEET_ID)) return;
  try {
    var ss = SpreadsheetApp.openById(JF.LOG_SHEET_ID),
      sh = ss.getSheetByName("File Activity");
    if (!sh) {
      sh = ss.insertSheet("File Activity");
      sh.appendRow([
        "When",
        "Action",
        "Person",
        "File",
        "Size (KB)",
        "Where",
        "File ID",
      ]);
    }
    var tz = ss.getSpreadsheetTimeZone() || "Asia/Kolkata";
    sh.getRange(sh.getLastRow() + 1, 1, 1, 7)
      .setNumberFormat("@")
      .setValues([
        [
          Utilities.formatDate(new Date(), tz, "yyyy-MM-dd HH:mm"),
          action,
          String(user || JF.APP),
          String(name || ""),
          String(Math.round((Number(bytes) || 0) / 1024)),
          String(where || ""),
          String(id || ""),
        ],
      ]);
  } catch (e) {
    console.warn("jfLog_: " + e);
  }
}
