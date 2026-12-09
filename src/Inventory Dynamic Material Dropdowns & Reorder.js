/**
 * Jaroi - sheet-side helpers used by the web app (keep this file in the same Apps Script project as Code.gs).
 *
 * The spreadsheet is now plain storage: it holds only what people type. All calculations (stock, purchase status,
 * PO balance, BOM stock check, checks, IDs) are done by the web app in Code.gs - no sheet formulas recalculating.
 * There is no sheet menu, no on-edit automation, no dropdown rules and no row locks any more: everything goes
 * through the web app, which checks every entry itself.
 *
 * ONE-TIME SETUP after pasting the new code: run removeSheetFormulas() once from the script editor (see the bottom).
 *
 * Assumptions: headers are on row 2, data starts on row 3. Master sheet: Materials (Material ID + Product headers).
 */

const INV_CFG = {
  masterSheet: "Materials",
  requirementsSheet: "Requirements",
  productionSheet: "Production Information",
  woHeader: "WO#",
  headerRow: 2,
  firstDataRow: 3,
};

/** Admin-only functions below refuse to run unless the person executing is the account running the script
 *  (script editor). This stops any web-app visitor from calling them directly from the browser. */
function ownerOnlyTools_() {
  const e = Session.getEffectiveUser().getEmail(),
    a = Session.getActiveUser().getEmail();
  if (!e || a !== e) throw new Error("Not allowed.");
}

/* ------------------------------------------------------------------
 * AUTO MATERIAL ID  (Materials sheet, column A) - used when a material is added in the web app.
 * Format: PREFIX-001, built from the Product name:
 *   - same Product name already has IDs  -> reuse its prefix, next number (BIRP-004)
 *   - one word product                   -> first 3 letters   (Blade -> BLA-001)
 *   - several words                      -> first 3 letters of word 1 + first letter
 *                                           of word 2          (Air Gun -> AIRG-001)
 *   - prefix already used by another product -> one more letter is added until unique
 * Existing IDs are never changed. Text in (brackets) is ignored when building the prefix.
 * ------------------------------------------------------------------ */

function getProductColumn_(sh) {
  const lastCol = sh.getLastColumn();
  if (!lastCol) return 0;
  const headers = sh
    .getRange(INV_CFG.headerRow, 1, 1, lastCol)
    .getDisplayValues()[0];
  const idx = headers.findIndex(
    (h) => String(h).trim().toLowerCase() === "product",
  );
  return idx + 1; // 0 when there is no Product header
}

/** rowNumbers = sheet row numbers to fill, or null for all rows. Returns how many IDs were created. */
function generateMaterialIds_(rowNumbers) {
  const sh = SpreadsheetApp.getActive().getSheetByName(INV_CFG.masterSheet);
  if (!sh) throw new Error("Missing master sheet: " + INV_CFG.masterSheet);
  const pCol = getProductColumn_(sh);
  if (!pCol)
    throw new Error(
      'Materials needs a "Product" header on row ' + INV_CFG.headerRow + ".",
    );

  const lastRow = sh.getLastRow();
  if (lastRow < INV_CFG.firstDataRow) return 0;
  const n = lastRow - INV_CFG.firstDataRow + 1;

  const ids = sh
    .getRange(INV_CFG.firstDataRow, 1, n, 1)
    .getValues()
    .map((r) => r[0]);
  const products = sh
    .getRange(INV_CFG.firstDataRow, pCol, n, 1)
    .getValues()
    .map((r) => r[0]);
  const only = rowNumbers
    ? new Set(
        rowNumbers
          .filter((r) => r >= INV_CFG.firstDataRow && r <= lastRow)
          .map((r) => r - INV_CFG.firstDataRow),
      )
    : null;

  const plan = planMaterialIds_(ids, products, only);
  if (!plan.changed.length) return 0;

  if (plan.changed.length <= 25) {
    plan.changed.forEach((i) =>
      sh.getRange(INV_CFG.firstDataRow + i, 1).setValue(plan.ids[i]),
    );
  } else {
    sh.getRange(INV_CFG.firstDataRow, 1, n, 1).setValues(
      plan.ids.map((v) => [v]),
    );
  }
  SpreadsheetApp.flush();
  return plan.changed.length;
}

const ID_RULES = { prefixLetters: 3, separator: "-", digits: 3 };

function normalizeProductKey_(name) {
  return String(name || "")
    .replace(/\s+/g, " ")
    .trim()
    .toLowerCase();
}

/** Ordered list of prefix candidates for a product name. */
function prefixCandidates_(name) {
  const n = ID_RULES.prefixLetters;
  const toWords = (text) =>
    String(text || "")
      .toUpperCase()
      .replace(/[^A-Z0-9]+/g, " ")
      .trim()
      .split(" ")
      .filter(Boolean);
  let words = toWords(String(name || "").replace(/\([^)]*\)/g, " "));
  if (!words.length) words = toWords(name); // name was only "(something)"
  if (!words.length) return ["MAT"];
  const first = words[0];
  const rest = words.slice(1).join("");
  const out = [];
  if (rest) {
    const head = first.slice(0, n);
    for (let k = 1; k <= rest.length; k++) out.push(head + rest.slice(0, k));
  } else {
    out.push(first.slice(0, n));
    for (let k = n + 1; k <= first.length; k++) out.push(first.slice(0, k));
  }
  return out;
}

/**
 * Pure planner. ids/products are parallel arrays (one entry per Materials data row).
 * Fills blank IDs only (optionally just the row indexes in onlyIdx). Never changes an existing ID.
 */
function planMaterialIds_(ids, products, onlyIdx) {
  const owner = {}; // prefix  -> product key that owns it
  const prefixOfProduct = {}; // product key -> prefix
  const maxNo = {}; // prefix  -> highest number used
  ids.forEach((raw, i) => {
    const m = String(raw || "")
      .trim()
      .match(/^(.+)-(\d+)$/);
    if (!m) return;
    const p = m[1].toUpperCase();
    maxNo[p] = Math.max(maxNo[p] || 0, parseInt(m[2], 10));
    const key = normalizeProductKey_(products[i]);
    if (!key) return;
    if (!(p in owner)) owner[p] = key;
    if (!(key in prefixOfProduct)) prefixOfProduct[key] = p;
  });

  const out = ids.slice();
  const changed = [];
  products.forEach((prod, i) => {
    if (String(out[i] || "").trim()) return;
    const key = normalizeProductKey_(prod);
    if (!key) return;
    if (onlyIdx && !onlyIdx.has(i)) return;

    let prefix = prefixOfProduct[key];
    if (!prefix) {
      const cands = prefixCandidates_(prod);
      prefix = cands.find((c) => !(c in owner) || owner[c] === key);
      for (let s = 2; !prefix; s++) {
        // last resort: BASE2, BASE3 ...
        const c = cands[0] + s;
        if (!(c in owner) || owner[c] === key) prefix = c;
      }
      owner[prefix] = key;
      prefixOfProduct[key] = prefix;
    }
    maxNo[prefix] = (maxNo[prefix] || 0) + 1;
    out[i] =
      prefix +
      ID_RULES.separator +
      String(maxNo[prefix]).padStart(ID_RULES.digits, "0");
    changed.push(i);
  });
  return { ids: out, changed: changed };
}

/* ------------------------------------------------------------------
 * BOM (Production Information) ACTIONS - called by the web app.
 *   Issue                    - full quantity still to issue (stock must cover it)
 *   Issue with Available Qty - issue what is in stock now
 *   Raise Requirement        - send the shortage to Requirements
 *   Hold                     - just mark the line
 * ------------------------------------------------------------------ */
const PROD_CFG = {
  orderQty: "Order Qty",
  issuedQty: "Issued Qty",
  action: "Action",
  actionStatus: "Action Status",
  actions: ["Issue", "Issue with Available Qty", "Raise Requirement", "Hold"],
  issuesSheet: "Issues",
};

/** 1-based column of a header on row 2 (case-insensitive), 0 if missing. */
function headerIndex_(sh, name) {
  return (
    hdrs_(sh).findIndex((x) => x.toLowerCase() === String(name).toLowerCase()) +
    1
  );
}

/** Who is doing it: the web-app login (set by the web app before an action). */
var ACTING_USER_ = "";
/** Extra details typed in the web app's Action form: { challan, issuedTo, reqBy }. */
var ACTION_EXTRA_ = {};
function actingUser_() {
  if (ACTING_USER_) return ACTING_USER_;
  try {
    return Session.getActiveUser().getEmail() || "";
  } catch (e) {
    return "";
  }
}

/** Runs one action on one BOM line. The caller holds the script lock.
 *  pre = {hd, v}: the header and the line, already read by the caller. Returns {wrote: other sheets written,
 *  set: BOM cells changed, avail: available stock after the action} so the reply needs no re-read. */
function runProductionAction_(sh, row, action, pre) {
  const hd = (pre ? pre.hd : hdrs_(sh)).map((x) => String(x).toLowerCase()),
    lc = hd.length;
  const col = (n) => hd.indexOf(String(n).toLowerCase()) + 1;
  const idC = col("Material ID"),
    qtyC = col(PROD_CFG.orderQty),
    woC = col(INV_CFG.woHeader),
    stC = col(PROD_CFG.actionStatus),
    isC = col(PROD_CFG.issuedQty);
  if (!idC || !qtyC || !stC || !isC)
    throw new Error(
      "Production Information needs Material ID, Order Qty, Action Status and Issued Qty columns.",
    );
  if (PROD_CFG.actions.indexOf(action) < 0) throw new Error("Unknown action.");

  const v = pre ? pre.v : sh.getRange(row, 1, 1, lc).getValues()[0],
    at = (c) => (c ? v[c - 1] : "");
  const matId = String(at(idC) || "").trim();
  const qty = Number(at(qtyC));
  const wo = at(woC);
  const issuedSoFar = Number(at(isC)) || 0;
  const pending = qty - issuedSoFar;
  const status = String(at(stC) || "");

  const today = bizDay_(0);
  const dateTxt = fmtDate_(today);
  const note = "Production Information row " + row;
  if (issuedSoFar > 0 && pending <= 0)
    throw new Error(
      "This line is already fully issued (" + issuedSoFar + " of " + qty + ").",
    );

  if (action === "Hold") {
    const st =
      "On hold | " +
      dateTxt +
      (issuedSoFar > 0 ? " | issued " + issuedSoFar + " of " + qty : "");
    sh.getRange(row, stC).setValue(st);
    return { wrote: [], set: { "Action Status": st } };
  }

  if (!matId) throw new Error("Select a Material ID first.");
  if (!(qty > 0)) throw new Error("Enter an Order Qty greater than 0 first.");

  const available = getAvailableQty_(matId);
  if (available === null)
    throw new Error("Material " + matId + " was not found in Materials.");

  if (action === "Issue") {
    if (available < pending) {
      throw new Error(
        "Not enough stock: available " +
          available +
          ", still to issue " +
          pending +
          ".\n\n" +
          (available > 0
            ? 'Pick "Issue with Available Qty" to issue ' +
              available +
              ' now, or "Raise Requirement".'
            : 'Pick "Raise Requirement".'),
      );
    }
    const set = issueFromProduction_(sh, row, {
      matId,
      wo,
      issueQty: pending,
      qty,
      issuedSoFar,
      today,
      dateTxt,
      note,
      part: false,
    });
    return { wrote: ["issues"], set: set, avail: available - pending };
  }

  if (action === "Issue with Available Qty") {
    if (available <= 0)
      throw new Error(
        "No stock is available for " + matId + '. Use "Raise Requirement".',
      );
    if (available >= pending)
      throw new Error(
        "Stock (" +
          available +
          ") covers the full quantity (" +
          pending +
          '). Use "Issue" instead.',
      );
    const set = issueFromProduction_(sh, row, {
      matId,
      wo,
      issueQty: available,
      qty,
      issuedSoFar,
      today,
      dateTxt,
      note,
      part: true,
    });
    return { wrote: ["issues"], set: set, avail: 0 };
  }

  // Raise Requirement
  if (/^Requirement raised/.test(status))
    throw new Error("Already done: " + status);
  const shortBy = pending - Math.max(available, 0);
  if (shortBy <= 0)
    throw new Error(
      "Stock is available (" + available + '). Use "Issue" instead.',
    );
  const req = SpreadsheetApp.getActive().getSheetByName(
    INV_CFG.requirementsSheet,
  );
  if (!req) throw new Error("Missing sheet: " + INV_CFG.requirementsSheet);
  const target = nextEmptyRow_(req, "Req Dt"),
    reqId = nextIds_("requirements", 1)[0];
  const opt = { "Req ID": reqId };
  if (ACTION_EXTRA_.reqBy) opt["Required by(Date)"] = ACTION_EXTRA_.reqBy;
  if (actingUser_()) opt["Requested by"] = actingUser_();
  fastWrite_(
    req,
    target,
    {
      "Req Dt": today,
      "Material ID": matId,
      "Required Qty": shortBy,
      Reason: "WO requirement",
      "WO#": wo,
      Remarks: note,
    },
    opt,
  );
  poStamp_([{ row: target, id: reqId, dt: today, mat: matId }]);
  const st =
    "Requirement raised " + reqId + " | " + dateTxt + " | Qty " + shortBy;
  sh.getRange(row, stC).setValue(st);
  return {
    wrote: ["requirements", "pos"],
    set: { "Action Status": st },
    avail: available,
  };
}

/** Writes the Issues row, then Issued Qty / Action Status on the BOM line. */
function issueFromProduction_(sh, row, o) {
  const issues = SpreadsheetApp.getActive().getSheetByName(
    PROD_CFG.issuesSheet,
  );
  if (!issues) throw new Error("Missing sheet: " + PROD_CFG.issuesSheet);
  const target = nextEmptyRow_(issues, "Issue Dt"),
    issueId = nextIds_("issues", 1)[0];
  const opt = { "Issue ID": issueId };
  if (actingUser_()) opt["Issued by"] = actingUser_();
  if (ACTION_EXTRA_.challan) opt["Issue Slip/Challan#"] = ACTION_EXTRA_.challan;
  if (ACTION_EXTRA_.issuedTo) opt["Issued to"] = ACTION_EXTRA_.issuedTo;
  fastWrite_(
    issues,
    target,
    {
      "Issue Dt": o.today,
      "WO#": o.wo,
      "Material ID": o.matId,
      "Issue Qty": o.issueQty,
      Remarks: o.note,
    },
    opt,
  );

  const total = o.issuedSoFar + o.issueQty,
    set = {
      "Issued Qty": total,
      "Action Status": o.part
        ? "Part issued " +
          issueId +
          " | " +
          o.dateTxt +
          " | " +
          total +
          " of " +
          o.qty +
          " | pending " +
          (o.qty - total)
        : "Issued " +
          issueId +
          " | " +
          o.dateTxt +
          " | Qty " +
          o.issueQty +
          (o.issuedSoFar > 0 ? " | total " + total : ""),
    };
  fastWrite_(sh, row, set);
  return set;
}

/** Map of Material ID -> Available (calculated by the web app, same rule as the old Stock Summary). */
function getAvailableMap_() {
  const T = mat_().T,
    g = ix_(T),
    map = new Map();
  T.d.forEach((r) => {
    const id = String(g(r, "Material ID")).trim();
    if (id && !map.has(id)) map.set(id, stockOf_(id).avail);
  });
  return map;
}
/** Available for one Material ID; null if it is not in Materials. */
function getAvailableQty_(matId) {
  return availOf_(matId);
}

/* ---------- dates ----------
 * Your team works on India time. "Today" is always the India calendar day, and every date is stored as midnight in the
 * spreadsheet's own time zone - so the sheet shows the same day the user picked, whatever time zone the file is set to. */
const BIZ_TZ = "Asia/Kolkata";
function sheetTz_() {
  try {
    return SpreadsheetApp.getActive().getSpreadsheetTimeZone() || BIZ_TZ;
  } catch (e) {
    return BIZ_TZ;
  }
}
/** One date format for every screen and every user, whatever their computer's language/region: 04-Nov-2026. */
const DATE_FMT = "dd-MMM-yyyy";
function fmtDate_(d) {
  return Utilities.formatDate(d, sheetTz_(), DATE_FMT);
}
function sheetDate_(ymd) {
  return Utilities.parseDate(String(ymd), sheetTz_(), "yyyy-MM-dd");
}
function bizDay_(addDays) {
  const p = Utilities.formatDate(new Date(), BIZ_TZ, "yyyy-MM-dd")
    .split("-")
    .map(Number);
  return sheetDate_(
    Utilities.formatDate(
      new Date(Date.UTC(p[0], p[1] - 1, p[2] + (addDays || 0), 12)),
      "UTC",
      "yyyy-MM-dd",
    ),
  );
}

/** First data row whose cell under the given header is empty (adds a row if the sheet is full). */
function nextEmptyRow_(sh, headerName) {
  const c = headerIndex_(sh, headerName);
  if (!c)
    throw new Error(
      sh.getName() +
        ' needs a "' +
        headerName +
        '" header on row ' +
        INV_CFG.headerRow +
        ".",
    );
  // Only the rows that hold data are scanned (a deleted row in between is reused); everything below the last row is empty anyway.
  const f = INV_CFG.firstDataRow,
    last = sh.getLastRow(),
    n = last - f + 1;
  if (n > 0) {
    const vals = sh.getRange(f, c, n, 1).getValues();
    const i = vals.findIndex((r) => r[0] === "" || r[0] === null);
    if (i >= 0) return f + i;
  }
  const r = Math.max(f, last + 1);
  if (r > sh.getMaxRows()) sh.insertRowsAfter(sh.getMaxRows(), 500); // sheet full: add room for the next 500 entries in one go
  return r;
}

/* ------------------------------------------------------------------
 * AUTOMATIC REQUIREMENTS WHEN STOCK GOES BELOW MSL
 * Rule = the stock "Reorder" flag: Available + On order < MSL.
 * A material gets a new requirement only when it has no PENDING requirement
 * (Purchase status not yet Ordered / Part received / Received / Cancelled - e.g. "Waiting for purchase", "On hold", "Query from purchase").
 * Once purchase orders it, the PO balance counts as "On order" and the flag clears; if stock is still short after
 * it is received or cancelled, a new requirement is raised.   Required Qty = MSL - (Available + On order).
 * Runs: right after stock changes in the web app, and every 15 minutes (also refreshes the Summary tab, if one exists).
 * ------------------------------------------------------------------ */
const AUTO_REQ = {
  reason: "MSL replenishment",
  by: "Auto (MSL)",
  leadDays: 7,
  done: ["received", "cancelled by purchase", "ordered", "part received"],
}; // a requirement in any OTHER state is still pending

/** waitMs = how long to wait for the save lock (from the web app). The 15-minute trigger calls it with an event object. */
function syncReorderRequirements(waitMs) {
  const fromTrigger = typeof waitMs !== "number";
  if (fromTrigger) warm_();
  let low = [];
  try {
    low = lowStock_();
  } catch (e) {
    low = [];
  } // worked out before the lock, from the cached data
  let raised = [];
  if (low.length) {
    const lock = LockService.getScriptLock();
    if (lock.tryLock(fromTrigger ? 20000 : waitMs)) {
      // busy: skip - the next run catches up
      try {
        raised = raiseReorderRequirements_();
      } finally {
        lock.releaseLock();
      }
    }
  }
  if (fromTrigger) {
    try {
      writeSummary_();
    } catch (e) {
      /* best effort */
    }
  }
  if (fromTrigger) {
    try {
      designSync_(true);
    } catch (e) {
      /* best effort */
    }
  } // design tasks finished in the Task Manager -> BOM team
  if (fromTrigger) {
    try {
      woReleaseDue_();
    } catch (e) {
      /* best effort */
    }
  }
  if (fromTrigger) {
    try {
      bomPush_(false);
    } catch (e) {
      /* best effort: next run tries again */
    }
  } // stock / issues changed -> Production sees it
  return raised;
}

/** Keeps the app's memory copy of every tab and every finished screen ready (each is rebuilt only if it changed),
 *  so people almost never wait for a full read of the sheet. Runs with the 15-minute check. */
function warm_() {
  STOCK_RAW.concat(["prod", "vendors", "wos"]).forEach((k) => {
    try {
      raw_(k);
    } catch (e) {
      /* next run */
    }
  });
  // finished screens too (rebuilt only if a save or the date changed them), so the first open of the day is instant
  [
    "materials",
    "stock",
    "prod",
    "pos",
    "openpos",
    "requirements",
    "issues",
    "receipts",
    "opening",
    "vendors",
    "wos",
  ].forEach((k) => {
    try {
      list_(k);
    } catch (e) {
      /* next run */
    }
  });
  try {
    woLink_(true);
  } catch (e) {
    /* Production sheet not reachable: the screens simply show no production details */
  }
}
/** Materials below MSL: [{id, msl, av, oo, need}] */
function lowStock_() {
  const out = [],
    T = mat_().T,
    g = ix_(T),
    seen = new Set();
  T.d.forEach((r) => {
    const id = String(g(r, "Material ID")).trim();
    if (!id || seen.has(mk_(id))) return;
    seen.add(mk_(id));
    const s = stockOf_(id);
    if (s.flag !== "Reorder") return;
    const need = s.msl - (s.avail + s.oo);
    if (need > 0)
      out.push({ id: id, msl: s.msl, av: s.avail, oo: s.oo, need: need });
  });
  return out;
}

/** Caller holds the script lock. Re-checks with current data, then writes the new requirements below the last used row. */
function raiseReorderRequirements_() {
  MEMO_ = {};
  const low = lowStock_();
  if (!low.length) return [];
  const pending = new Set();
  po_().forEach((o) => {
    if (
      o.has &&
      !blank_(o.mat) &&
      AUTO_REQ.done.indexOf(String(o.status).toLowerCase()) < 0
    )
      pending.add(mk_(o.mat));
  });
  const todo = low.filter((m) => !pending.has(mk_(m.id)));
  if (!todo.length) return [];

  const req = SpreadsheetApp.getActive().getSheetByName(
      INV_CFG.requirementsSheet,
    ),
    f = INV_CFG.firstDataRow;
  const rh = hdrs_(req).map((x) => x.toLowerCase());
  const rc = (n) => rh.indexOf(n.toLowerCase());
  const cId = rc("Req ID"),
    cMat = rc("Material ID"),
    cDt = rc("Req Dt"),
    cQty = rc("Required Qty"),
    cBy = rc("Required by(Date)"),
    cReason = rc("Reason"),
    cReqBy = rc("Requested by"),
    cRem = rc("Remarks");
  if ([cMat, cDt, cQty].some((i) => i < 0))
    throw new Error(
      "Requirements needs Material ID, Req Dt and Required Qty headers on row 2.",
    );
  // last row in use (Material ID or Req Dt filled)
  const lo = Math.min(cMat, cDt),
    hi = Math.max(cMat, cDt),
    nr = Math.max(1, req.getLastRow() - f + 1);
  const used = req.getRange(f, lo + 1, nr, hi - lo + 1).getValues();
  let lastUsed = -1;
  used.forEach((r, i) => {
    if (String(r[cMat - lo]).trim() !== "" || String(r[cDt - lo]).trim() !== "")
      lastUsed = i;
  });

  const start = f + lastUsed + 1,
    n = todo.length;
  if (start + n - 1 > req.getMaxRows())
    req.insertRowsAfter(req.getMaxRows(), start + n - 1 - req.getMaxRows());
  const now = bizDay_(0),
    due = bizDay_(AUTO_REQ.leadDays),
    cols = {},
    ids = nextIds_("requirements", n);
  const put = (c, fn) => {
    if (c >= 0) cols[c + 1] = fn;
  };
  put(cId, (m, i) => ids[i]);
  put(cDt, () => now);
  put(cMat, (m) => m.id);
  put(cQty, (m) => m.need);
  put(cBy, () => due);
  put(cReason, () => AUTO_REQ.reason);
  put(cReqBy, () => AUTO_REQ.by);
  put(
    cRem,
    (m) =>
      "Auto: available " +
      m.av +
      (m.oo ? " + on order " + m.oo : "") +
      " is below MSL " +
      m.msl,
  );
  const cs = Object.keys(cols)
    .map(Number)
    .sort((a, b) => a - b);
  for (let i = 0; i < cs.length; ) {
    let j = i;
    while (j + 1 < cs.length && cs[j + 1] === cs[j] + 1) j++;
    const run = cs.slice(i, j + 1);
    req
      .getRange(start, cs[i], n, run.length)
      .setValues(todo.map((m, k) => run.map((c) => cols[c](m, k))));
    i = j + 1;
  }
  poStamp_(
    todo.map((m, i) => ({ row: start + i, id: ids[i], dt: now, mat: m.id })),
  );
  bust_(["requirements", "pos"]);
  return todo.map((m, i) => ({
    row: start + i,
    id: ids[i],
    mat: m.id,
    qty: m.need,
  }));
}

/** Run once from the script editor (removeSheetFormulas does it for you): reorder check + Summary refresh every 15 minutes. */
function installHourlyReorderSync() {
  ownerOnlyTools_();
  ScriptApp.getProjectTriggers().forEach((t) => {
    if (t.getHandlerFunction() === "syncReorderRequirements")
      ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger("syncReorderRequirements")
    .timeBased()
    .everyMinutes(15)
    .create();
}

/* ------------------------------------------------------------------
 * SUMMARY TAB - plain numbers written by the script (no formulas). Refreshed every 15 minutes.
 * Rows are found by their label in column A, so moving them around is fine.
 * ------------------------------------------------------------------ */
function writeSummary_() {
  const sh = SpreadsheetApp.getActive().getSheetByName("Summary");
  if (!sh) return;
  const n = sh.getLastRow();
  if (n < 1) return;
  MEMO_ = {};
  const req = list_("requirements"),
    st = list_("stock"),
    op = list_("openpos");
  const ri = req.h.indexOf("Purchase status") + 1,
    si = st.h.indexOf("Flag") + 1,
    pi = op.h.indexOf("Position") + 1;
  const cnt = (T, i, vals) =>
    T.d.filter((r) => vals.indexOf(String(r[i])) >= 0).length;
  const m = {
    "requirements raised": req.d.length,
    "waiting for purchase": cnt(req, ri, ["Waiting for purchase"]),
    "ordered, nothing received": cnt(req, ri, ["Ordered"]),
    "part received": cnt(req, ri, ["Part received"]),
    "received in full": cnt(req, ri, ["Received"]),
    "on hold, cancelled or query": cnt(req, ri, [
      "On hold",
      "Cancelled by purchase",
      "Query from purchase",
    ]),
    "overdue arrivals": cnt(op, pi, ["Overdue"]),
    "materials below msl": cnt(st, si, ["Reorder"]),
    "negative stock": cnt(st, si, ["NEGATIVE STOCK"]),
    "opening stock not entered": cnt(st, si, ["Opening not entered"]),
    "materials in master": st.d.length,
  };
  const a = sh.getRange(1, 1, n, 2).getValues();
  let changed = false;
  a.forEach((r) => {
    const k = String(r[0]).trim().toLowerCase();
    if (k in m) {
      r[1] = m[k];
      changed = true;
    }
  });
  if (changed) sh.getRange(1, 1, n, 2).setValues(a);
}

/* =====================================================================
 * ONE-TIME MIGRATION - run removeSheetFormulas() ONCE from the script editor after pasting the new code.
 * (Make a copy of the spreadsheet first: File > Make a copy.)
 *   1. Header cells and the ID columns (Req ID, Receipt ID, Issue ID, Alloc ID, Vendor ID) are turned into plain values.
 *   2. Every other formula in the data tabs is cleared - the web app calculates those columns now.
 *   3. The "Stock Summary" and "Open POs" tabs are deleted (the web app builds both screens itself).
 *   4. Dropdown rules, the old row / column locks and the on-edit trigger are removed.
 *   5. The Summary tab gets plain numbers, and the 15-minute reorder + Summary refresh is (re)installed.
 * Safe to run again: a second run finds nothing left to do.
 * ===================================================================== */
const MIGRATE_SHEETS = [
  "Requirements",
  "Purchase Orders",
  "Production Information",
  "Opening & MSL",
  "Receipts",
  "Issues",
  "Allocations",
  "Adjustments",
  "Vendor Master",
  "Materials",
];
const MIGRATE_IDCOLS = {
  Requirements: "Req ID",
  Receipts: "Receipt ID",
  Issues: "Issue ID",
  Allocations: "Alloc ID",
  "Vendor Master": "Vendor ID",
};
const MIGRATE_DROP = ["Stock Summary", "Open POs"];

function removeSheetFormulas() {
  ownerOnlyTools_();
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  const ss = SpreadsheetApp.getActive(),
    log = [];
  try {
    MIGRATE_SHEETS.forEach((name) => {
      const sh = ss.getSheetByName(name);
      if (!sh) {
        log.push(name + ": not found, skipped");
        return;
      }
      const lc = sh.getLastColumn();
      if (!lc) return;
      // 1) header row -> plain text
      const hr = sh.getRange(INV_CFG.headerRow, 1, 1, lc),
        hf = hr.getFormulas()[0];
      if (hf.some(Boolean)) {
        const hv = hr.getDisplayValues()[0],
          raw = hr.getValues()[0];
        hr.setValues([raw.map((x, i) => (hf[i] ? hv[i] : x))]);
      }
      const heads = hr
        .getDisplayValues()[0]
        .map((x) => String(x).trim().toLowerCase());
      const idCol = MIGRATE_IDCOLS[name]
        ? heads.indexOf(MIGRATE_IDCOLS[name].toLowerCase())
        : -1;
      // 2) data rows
      const f = INV_CFG.firstDataRow,
        n = sh.getLastRow() - f + 1;
      let cleared = 0,
        frozen = 0;
      if (n > 0) {
        const rg = sh.getRange(f, 1, n, lc),
          F = rg.getFormulas();
        if (idCol >= 0) {
          const col = sh.getRange(f, idCol + 1, n, 1),
            disp = col.getDisplayValues(),
            raw = col.getValues();
          if (F.some((r) => r[idCol])) {
            col.setValues(raw.map((r, i) => [F[i][idCol] ? disp[i][0] : r[0]]));
            frozen = disp.filter(
              (r, i) => F[i][idCol] && String(r[0]).trim() !== "",
            ).length;
          }
        }
        const a1 = [];
        for (let c = 0; c < lc; c++) {
          if (c === idCol) continue;
          let s = -1;
          for (let i = 0; i <= n; i++) {
            const hit = i < n && F[i][c] !== "";
            if (hit && s < 0) s = i;
            else if (!hit && s >= 0) {
              a1.push(sh.getRange(f + s, c + 1, i - s, 1).getA1Notation());
              cleared += i - s;
              s = -1;
            }
          }
        }
        for (let i = 0; i < a1.length; i += 400)
          sh.getRangeList(a1.slice(i, i + 400)).clearContent();
      }
      // 3) dropdown rules and old locks
      if (sh.getMaxRows() >= f)
        sh.getRange(
          f,
          1,
          sh.getMaxRows() - f + 1,
          sh.getMaxColumns(),
        ).clearDataValidations();
      let unlocked = 0;
      sh.getProtections(SpreadsheetApp.ProtectionType.RANGE).forEach((p) => {
        const d = p.getDescription();
        if (
          d === "Production line lock" ||
          d === "Inventory System - Auto column lock"
        ) {
          p.remove();
          unlocked++;
        }
      });
      log.push(
        name +
          ": " +
          cleared +
          " formula cells cleared" +
          (frozen ? ", " + frozen + " IDs kept as values" : "") +
          (unlocked ? ", " + unlocked + " locks removed" : ""),
      );
    });

    // 4) fresh caches, then the Summary tab as plain numbers (before its source tabs go away)
    bust_(STOCK_RAW.concat(["vendors", "prod"]));
    try {
      const sm = ss.getSheetByName("Summary");
      if (sm) {
        const r = sm.getRange(1, 2, sm.getLastRow(), 1),
          fm = r.getFormulas();
        if (fm.some((x) => x[0])) r.setValues(r.getValues());
      }
    } catch (e) {
      /* ignore */
    }
    try {
      writeSummary_();
      log.push("Summary: plain numbers, refreshed every 15 minutes");
    } catch (e) {
      log.push("Summary: " + e.message);
    }

    // 5) tabs that are now built by the web app
    MIGRATE_DROP.forEach((name) => {
      const sh = ss.getSheetByName(name);
      if (sh) {
        ss.deleteSheet(sh);
        log.push(name + ": tab deleted");
      }
    });

    // 6) triggers: no on-edit automation; reorder + Summary every 15 minutes
    ScriptApp.getProjectTriggers().forEach((t) => {
      const h = t.getHandlerFunction();
      if (h === "onEditInstalled" || h === "syncReorderRequirements")
        ScriptApp.deleteTrigger(t);
    });
    ScriptApp.newTrigger("syncReorderRequirements")
      .timeBased()
      .everyMinutes(15)
      .create();
    try {
      PropertiesService.getDocumentProperties().deleteProperty("AUTOMATION");
      PropertiesService.getScriptProperties().deleteProperty("MAT_DV_ROWS");
    } catch (e) {
      /* ignore */
    }
    const c = CacheService.getScriptCache();
    c.removeAll(["cfgf_n", "lists_n", "prodcols"]);
    bust_(STOCK_RAW.concat(["vendors", "prod"]));
  } finally {
    lock.releaseLock();
  }
  log.push("Done. The web app now does all calculations.");
  Logger.log(log.join("\n"));
  return log.join("\n");
}
