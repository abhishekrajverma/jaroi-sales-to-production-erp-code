/* WorkOrders.gs - Work Orders and WO / inquiry attachments.
   Same Apps Script project as Code.gs: all files share one global scope.
   Nothing here runs at load time, so file order does not matter. */
/* =====================================================================
 * WORK ORDERS - created here only. One row per WO + product + job (like the Production WO Master).
 * Save = written to the Work Orders tab (fast, under the save lock); then pushed to the Production ERP's
 * WO Master in a second, background call (api_woSync), so nobody waits for the other spreadsheet.
 * Lines removed from a WO are marked Cancelled in WO Master, never deleted (production logs refer to them).
 * ===================================================================== */
// Order details only - Job and Stages are planned by the Production manager in the Production ERP.
const WO_HEAD = [
  "WO No",
  "WO Dt",
  "Client",
  "Project No",
  "Product",
  "Qty",
  "Dispatch Date",
  "Priority",
  "Status",
  "Notes",
  "Created by",
  "Created on",
  "Production sync",
  "BOM lines",
  "Material cost",
  "Design",
  "Design task",
  "Final drawing",
  "Attachments",
  "Amount",
  "Discount",
  "Net amount",
  "Misc charges",
  "Special discount",
  "Grand total",
  "WO No status",
  "Inquiry ID",
  "Sales person",
  "Quotation#",
  "Quotation dt",
  "Phone#",
]; // from the New Project inquiry (own columns, not squeezed into Notes)   // WO No status: Pending = accounts give the WO No after the BOM   // money: per product line, then for the whole WO (same on every line)
const WO_PRI = ["Normal", "High", "Urgent"];
/** Accounts statuses. "Project no issued" is chosen automatically once a Project No is entered. Open = older WOs. */
const WO_STATUS = [
  "Payment not received",
  "Payment received",
  "Project no issued",
  "On hold",
  "Closed",
  "Cancelled",
  "Open",
];
const WO_MISC = ["Installation", "Cartage", "Packing", "Taxes"];
/** "10%" = percent of base, "500" = rupees. Returns the rupee value (never below 0). */
function pctOrAmt_(v, base, label) {
  v = String(v == null ? "" : v).replace(/[,\s₹]/g, "");
  if (!v) return 0;
  const m = v.match(/^(\d+(?:\.\d+)?)%$/);
  if (m) {
    const p = Number(m[1]);
    if (p > 100)
      throw new Error(label + ": a percentage cannot be more than 100%.");
    return Math.round(base * p) / 100;
  }
  if (!/^\d+(\.\d+)?$/.test(v))
    throw new Error(label + ": enter an amount (500) or a percentage (10%).");
  return Number(v);
}
/** Works out the money for a WO on the server (the browser shows the same sums, but these are the ones saved). */
function woMoney_(lines, misc, special) {
  let sub = 0;
  lines.forEach((l) => {
    const a = l.amount || 0,
      d = pctOrAmt_(l.discount, a, "Discount (" + l.product + ")");
    if (d > a)
      throw new Error("Discount on " + l.product + " is more than its amount.");
    l.net = r2_(a - d);
    sub += l.net;
  });
  sub = r2_(sub);
  const seen = {};
  const mis = (Array.isArray(misc) ? misc : [])
    .filter((m) => m && (m.type || String(m.val || "").trim()))
    .map((m) => {
      const ty = String(m.type || "");
      if (WO_MISC.indexOf(ty) < 0)
        throw new Error("Pick a miscellaneous charge from the list.");
      if (seen[ty]) throw new Error(ty + " is added twice.");
      seen[ty] = 1;
      const raw = String(m.val == null ? "" : m.val).replace(/\s/g, "");
      if (!raw) throw new Error("Enter the amount for " + ty + ".");
      return { type: ty, raw: raw, amt: r2_(pctOrAmt_(raw, sub, ty)) };
    });
  const total = r2_(sub + mis.reduce((x, m) => x + m.amt, 0)),
    sp = String(special == null ? "" : special).replace(/\s/g, ""),
    spAmt = r2_(pctOrAmt_(sp, total, "Special discount"));
  if (spAmt > total)
    throw new Error("Special discount is more than the total.");
  return {
    sub: sub,
    misc: mis,
    miscTxt: mis.map((m) => m.type + ": " + m.raw).join(" | "),
    total: total,
    special: sp,
    spAmt: spAmt,
    grand: r2_(total - spAmt),
  };
}
function woSheet_() {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName(SH.wos.s);
  if (
    sh &&
    sh.getLastRow() <= INV_CFG.headerRow &&
    hdrs_(sh).indexOf("Job") >= 0
  ) {
    ss.deleteSheet(sh);
    sh = null;
    HDR_ = {};
  } // empty tab from the first version: rebuild
  if (!sh) {
    sh = ss.insertSheet(SH.wos.s);
    sh.getRange(1, 1, 1, WO_HEAD.length).setValues([
      WO_HEAD.map((h, i) =>
        i < 10
          ? "Work order"
          : i < 13
            ? "Auto"
            : i < 15
              ? "Auto (BOM)"
              : "Auto (Task Manager)",
      ),
    ]);
    sh.getRange(INV_CFG.headerRow, 1, 1, WO_HEAD.length)
      .setValues([WO_HEAD])
      .setFontWeight("bold");
    sh.setFrozenRows(INV_CFG.headerRow);
    HDR_ = {};
  }
  const have = hdrs_(sh),
    miss = woHead_().filter((h) => have.indexOf(h) < 0); // columns added in a later version go at the end
  if (miss.length) {
    const c = have.filter(String).length + 1;
    if (sh.getMaxColumns() < c + miss.length - 1)
      sh.insertColumnsAfter(
        sh.getMaxColumns(),
        c + miss.length - 1 - sh.getMaxColumns(),
      );
    sh.getRange(1, c, 1, miss.length).setValues([miss.map(() => "Auto")]);
    sh.getRange(INV_CFG.headerRow, c, 1, miss.length)
      .setValues([miss])
      .setFontWeight("bold");
    HDR_ = {};
  }
  return sh;
}
function woLines_(o) {
  const seen = {};
  const lines = (Array.isArray(o.lines) ? o.lines : []).map((l) => {
    const p = txt_(l.product, 80),
      q = num_(l.qty, "Qty");
    if (!p) throw new Error("Every line needs a Product.");
    if (!(q > 0))
      throw new Error("Qty must be more than 0 on every line (" + p + ").");
    const k = lc_(p);
    if (seen[k])
      throw new Error(p + " is listed twice - put the total qty on one line.");
    seen[k] = 1;
    const amt = blank_(l.amount) ? 0 : num_(l.amount, "Amount");
    if (amt < 0) throw new Error("Amount cannot be negative (" + p + ").");
    return {
      product: p,
      qty: q,
      dispatch: blank_(l.dispatch) ? "" : date_(l.dispatch),
      amount: amt,
      discount: String(l.discount == null ? "" : l.discount)
        .replace(/\s/g, "")
        .slice(0, 20),
    };
  });
  if (!lines.length) throw new Error("Add at least one product line.");
  if (lines.length > 50) throw new Error("At most 50 product lines per WO.");
  return lines;
}
/** o = {wo, woDt, client, project, priority, status, notes, lines:[{product, job, qty, dispatch, stages}], edit, adopt} */
function api_woSave_x_(t, o) {
  access_(t, "wos");
  const s = ses_(t);
  needNE_(t, "wos", !!(o && o.edit));
  let wo = String((o && o.wo) || "").trim();
  const WO_RX = /^[A-Za-z0-9][A-Za-z0-9\-\/. ]{0,29}$/;
  const autoNo = !o.edit && !o.adopt && !wo; // new flow: accounts give the WO No after the BOM is published
  if (!autoNo) {
    if (!wo) throw new Error("WO No is required.");
    if (!WO_RX.test(wo))
      throw new Error("WO No can use letters, numbers, - / . only (max 30).");
  }
  const newNo = String(o.newWo || "").trim();
  if (newNo && !WO_RX.test(newNo))
    throw new Error("WO No can use letters, numbers, - / . only (max 30).");
  if (String(o.project || "").trim() && !WO_RX.test(String(o.project).trim()))
    throw new Error(
      "Project No can use letters, numbers, - / . only (max 30).",
    );
  const pri = String(o.priority || "Normal");
  let st = String(o.status || "Payment not received");
  if (String(o.project || "").trim() && /^payment/i.test(st))
    st = "Project no issued"; // a Project No means the project number has been issued
  if (WO_PRI.indexOf(pri) < 0)
    throw new Error("Pick a Priority from the list.");
  if (WO_STATUS.indexOf(st) < 0)
    throw new Error("Pick a Status from the list.");
  const lines = woLines_(o);
  let P = [];
  try {
    P = woLink_().products || [];
  } catch (e) {
    /* Production not reachable: any product is accepted */
  }
  if (P.length) {
    const ok = {};
    P.forEach((x) => (ok[lc_(x)] = x));
    lines.forEach((l) => {
      const m = ok[lc_(l.product)];
      if (!m)
        throw new Error(
          '"' +
            l.product +
            '" is not in the Production product list - pick one from the dropdown.',
        );
      l.product = m;
    });
  }
  const head = {
    woDt: blank_(o.woDt) ? today_() : date_(o.woDt),
    client: String(o.client || "")
      .trim()
      .slice(0, 100),
    project: String(o.project || "")
      .trim()
      .slice(0, 40),
    pri: pri,
    st: st,
    notes: String(o.notes || "")
      .trim()
      .slice(0, 500),
  };
  const extra = vals_(
    colDefs_("wos").map((c) => colField_(c, 1)),
    o.extra || {},
  );
  const money = woMoney_(lines, o.misc, o.special); // Admin's extra Work Order columns (filled by accounts)
  const fromProj = String(o.fromProject || "").trim();
  const chk = !o.edit && !o.adopt && wo ? wo : newNo; // a number already used in Production must be brought in on purpose
  if (chk) {
    let inProd = false;
    try {
      inProd = !!woLink_().wos[mk_(chk)];
    } catch (e) {
      /* Production not reachable: the push will report it */
    }
    if (inProd)
      throw new Error(
        "WO " +
          chk +
          ' already exists in Production. Use "Load from Production" to bring it into Work Orders.',
      );
  }
  return locked_(function () {
    const sh = woSheet_(),
      T = raw_("wos"),
      g = ix_(T),
      taken = (k) => T.d.some((r) => mk_(g(r, "WO No")) === mk_(k));
    if (autoNo) {
      // reference until accounts give the WO No: the Project No, else NEW-00001
      if (head.project) {
        if (taken(head.project))
          throw new Error(
            "Project No " +
              head.project +
              " is already used by another work order.",
          );
        wo = head.project;
      } else wo = woNewKey_(taken);
    }
    const mine = T.d.filter((r) => mk_(g(r, "WO No")) === mk_(wo));
    if (!o.edit && mine.length)
      throw new Error(
        "WO " + wo + " already exists - open it from the list to edit.",
      );
    if (o.edit && !mine.length)
      throw new Error(
        "CHANGED: WO " +
          wo +
          " no longer exists - the screen has been reloaded.",
      );
    const by = mine.length ? String(g(mine[0], "Created by")) : s.u,
      on = mine.length ? String(g(mine[0], "Created on")) : fmtDate_(today_());
    // Production only gets the WO once its BOM is published. Already there (sent before, or brought in from Production): edits go straight across.
    // Design starts only once accounts have filled the Project No: until then "Waiting for Project No" (no task, no BOM)
    let dz = mine.length
      ? String(g(mine[0], "Design") || "")
      : o.adopt || !tmOn_()
        ? ""
        : head.project
          ? "Sending to design"
          : "Waiting for Project No";
    const toDesign = /^waiting for project/i.test(dz)
      ? head.project
        ? ((dz = "Sending to design"), true)
        : false
      : !mine.length && dz === "Sending to design";
    const dt = mine.length ? String(g(mine[0], "Design task") || "") : "",
      fd = mine.length ? String(g(mine[0], "Final drawing") || "") : "",
      atf = mine.length ? String(g(mine[0], "Attachments") || "") : "";
    // WO No: Pending until accounts give it (only after the BOM is published); then the order is renamed everywhere and released
    let noSt = mine.length
        ? String(g(mine[0], "WO No status") || "")
        : autoNo
          ? "Pending"
          : "",
      key = wo,
      given = false;
    if (/^pending/i.test(noSt)) {
      if (newNo) {
        if (!(bomPublished_(wo) && designOk_(dz)))
          throw new Error(
            "The WO No can be given once the design is approved and the BOM is published.",
          );
        if (mk_(newNo) !== mk_(wo) && taken(newNo))
          throw new Error(
            "WO " + newNo + " is already used by another work order.",
          );
        key = newNo;
        given = true;
        noSt = "Given " + fmtDate_(today_()) + " by " + s.u;
      } else if (/^NEW-/i.test(wo) && head.project) {
        // Project No filled: it becomes the reference (nothing else uses NEW-... yet)
        if (taken(head.project))
          throw new Error(
            "Project No " +
              head.project +
              " is already used by another work order.",
          );
        key = head.project;
      }
    }
    const held = /^pending/i.test(noSt);
    const sent =
      !held &&
      (!!o.adopt ||
        mine.some((r) =>
          /^(synced|failed|pending)/i.test(String(g(r, "Production sync"))),
        ) ||
        (bomPublished_(wo) && designOk_(dz)));
    const syncTxt = sent
      ? "Pending"
      : !designOk_(dz)
        ? "Waiting for design"
        : held && bomPublished_(wo)
          ? "Waiting for WO No"
          : "Waiting for BOM";
    let link = null; // made from a closed inquiry: checked before anything is written
    if (fromProj && !o.edit) {
      const ps = SpreadsheetApp.getActive().getSheetByName(SH.projects.s),
        P = raw_("projects"),
        pg = ix_(P);
      const pr =
        ps &&
        P.d.find(
          (r) =>
            String(
              pg(r, "Inquiry ID") || idFor_("projects", r[0]),
            ).toUpperCase() === fromProj.toUpperCase(),
        );
      if (!pr)
        throw new Error(
          "Inquiry " + fromProj + " was not found - it may have been deleted.",
        );
      const was = String(pg(pr, "Work Order")).trim();
      if (was)
        throw new Error(
          "Inquiry " + fromProj + " already has work order " + was + ".",
        );
      link = {
        sh: ps,
        row: pr[0],
        col: headerIndex_(ps, "Work Order"),
        id: String(pg(pr, "Inquiry ID") || fromProj),
        sales: String(pg(pr, PROJ_BY) || ""),
      };
      if (!link.col) link = null;
    }
    if (mine.length)
      dropRows_(
        sh,
        mine.map((r) => r[0]),
      );
    const keep = (n) => (mine.length ? String(g(mine[0], n) || "") : "");
    const inq = {
      id: link ? link.id : keep("Inquiry ID"),
      sales: link ? link.sales : keep("Sales person"),
      qno: txt_(o.qno, 40) || "",
      qdt: blank_(o.qdt) ? "" : date_(o.qdt),
      phone: txt_(o.phone, 30) || "",
    };
    const hd = hdrs_(sh),
      at = (n) => hd.indexOf(n);
    const rows = lines.map((l) => {
      const r = hd.map(() => "");
      const put = (n, v) => {
        const i = at(n);
        if (i >= 0) r[i] = v;
      };
      put("WO No", key);
      put("WO No status", noSt);
      put("WO Dt", head.woDt);
      put("Client", head.client);
      put("Project No", head.project);
      put("Product", l.product);
      put("Qty", l.qty);
      put("Dispatch Date", l.dispatch);
      put("Priority", head.pri);
      put("Status", head.st);
      put("Notes", head.notes);
      put("Created by", by);
      put("Created on", on);
      put("Production sync", syncTxt);
      put("Design", dz);
      put("Design task", dt);
      put("Final drawing", fd);
      put("Attachments", atf);
      put("Inquiry ID", inq.id);
      put("Sales person", inq.sales);
      put("Quotation#", inq.qno);
      put("Quotation dt", inq.qdt);
      put("Phone#", inq.phone);
      put("Amount", l.amount || "");
      put("Discount", l.discount);
      put("Net amount", l.amount ? l.net : "");
      put("Misc charges", money.miscTxt);
      put("Special discount", money.special);
      put("Grand total", money.grand || "");
      Object.keys(extra).forEach((n) => put(n, extra[n]));
      return r;
    });
    const start = Math.max(INV_CFG.firstDataRow, sh.getLastRow() + 1);
    if (start + rows.length - 1 > sh.getMaxRows())
      sh.insertRowsAfter(sh.getMaxRows(), rows.length + 200);
    sh.getRange(start, 1, rows.length, hd.length).setValues(rows);
    const bump = ["wos"];
    if (link) {
      link.sh.getRange(link.row, link.col).setValue(key);
      bump.push("projects");
    } // the inquiry now shows its work order (and leaves the red count)
    if (mine.length && mk_(key) !== mk_(wo))
      bump.push.apply(bump, woRenameRefs_(wo, key)); // BOM lines and the inquiry follow the new number
    bust_(bump);
    return {
      wo: key,
      was: wo,
      lines: rows.length,
      push: sent,
      given: given,
      pendingNo: held,
      design: toDesign,
      waitProject: /^waiting for project/i.test(dz),
      grand: money.grand,
      status: st,
    };
  });
}
/** NEW-00001, NEW-00002 ... (reference of a work order that has neither a Project No nor a WO No yet). */
function woNewKey_(taken) {
  const P = PropertiesService.getScriptProperties();
  let n = Number(P.getProperty("seq_wonew")) || 0,
    k;
  do {
    n++;
    k = "NEW-" + String(n).padStart(5, "0");
  } while (taken(k));
  P.setProperty("seq_wonew", String(n));
  return k;
}
/** The order's number changed (NEW -> Project No, or Project No -> WO No): BOM lines and the inquiry follow. Caller holds the lock. */
function woRenameRefs_(from, to) {
  const ss = SpreadsheetApp.getActive(),
    out = [];
  [
    [INV_CFG.productionSheet, INV_CFG.woHeader, "prod"],
    [SH.projects.s, "Work Order", "projects"],
  ].forEach((x) => {
    const sh = ss.getSheetByName(x[0]);
    if (!sh) return;
    const c = headerIndex_(sh, x[1]);
    if (!c) return;
    const n = sh.getLastRow() - INV_CFG.firstDataRow + 1;
    if (n < 1) return;
    const rg = sh.getRange(INV_CFG.firstDataRow, c, n, 1),
      v = rg.getValues();
    let hit = 0;
    v.forEach((r) => {
      if (mk_(r[0]) === mk_(from)) {
        r[0] = to;
        hit++;
      }
    });
    if (hit) {
      rg.setValues(v);
      out.push(x[2]);
    }
  });
  return out;
}
/** Work orders still waiting for accounts to give the WO No (their BOM lines are hidden from Inventory). */
function woHeld_() {
  if (MEMO_.woHeld) return MEMO_.woHeld;
  const T = raw_("wos"),
    g = ix_(T),
    set = {};
  T.d.forEach((r) => {
    if (/^pending/i.test(String(g(r, "WO No status"))))
      set[mk_(g(r, "WO No"))] = 1;
  });
  return (MEMO_.woHeld = set);
}
/** Accounts' inbox on Work Orders: closed inquiries to turn into work orders + BOMs published that need a WO No. */
function woNeedNo_() {
  const T = raw_("wos"),
    g = ix_(T),
    m = {},
    out = [];
  T.d.forEach((r) => {
    const k = mk_(g(r, "WO No"));
    if (!/^pending/i.test(String(g(r, "WO No status")))) return;
    if (!m[k]) {
      m[k] = {
        ref: String(g(r, "WO No")),
        client: String(g(r, "Client") || ""),
        project: String(g(r, "Project No") || ""),
        design: String(g(r, "Design") || ""),
        items: [],
      };
      out.push(m[k]);
    }
    m[k].items.push(String(g(r, "Product")) + " x " + g(r, "Qty"));
  });
  return out.filter((x) => designOk_(x.design) && bomPublished_(x.ref));
}
function api_woInbox(t) {
  access_(t, "wos");
  return { proj: projClosed_(), needNo: woNeedNo_() };
}

/** Pushes one WO from the Work Orders tab to the Production ERP's WO Master (update matching rows, add new ones,
 *  mark removed lines Cancelled). Then writes the result into the Production sync column. */
function api_woSync_x_(t, wo) {
  if (t !== null) access_(t, "wos"); // null = called by the app itself (BOM publish / 15-minute job)
  wo = String(wo || "").trim();
  if (!wo) throw new Error("WO No is missing.");
  MEMO_ = {};
  const T = raw_("wos"),
    g = ix_(T),
    mine = T.d.filter((r) => mk_(g(r, "WO No")) === mk_(wo));
  if (!mine.length) throw new Error("WO " + wo + " was not found.");
  // The rule lives here, not in the browser: a WO that has never been sent waits until its BOM is published
  // (an old page still open in someone's browser cannot push it early).
  if (/^pending/i.test(String(g(mine[0], "WO No status"))))
    return { wo: wo, ok: true, waiting: true, msg: "Waiting for WO No" };
  if (
    !mine.some((r) =>
      /^(synced|failed|pending)/i.test(String(g(r, "Production sync"))),
    ) &&
    !(bomPublished_(wo) && designOk_(g(mine[0], "Design")))
  )
    return {
      wo: wo,
      ok: true,
      waiting: true,
      msg: designOk_(g(mine[0], "Design"))
        ? "Waiting for BOM"
        : "Waiting for design",
    };
  let msg;
  try {
    msg = woPush_(
      wo,
      mine.map((r) => ({
        product: g(r, "Product"),
        qty: nv_(g(r, "Qty")),
        dispatch: g(r, "Dispatch Date"),
        pri: g(r, "Priority"),
        st: g(r, "Status"),
        notes: g(r, "Notes"),
        client: g(r, "Client"),
        project: g(r, "Project No"),
      })),
    );
  } catch (e) {
    msg = "Failed: " + String(e.message || e).slice(0, 180);
  }
  locked_(function () {
    const sh = woSheet_(),
      c = hdrs_(sh).indexOf("Production sync") + 1;
    if (!c) return;
    const T2 = raw_("wos"),
      g2 = ix_(T2);
    T2.d
      .filter((r) => mk_(g2(r, "WO No")) === mk_(wo))
      .forEach((r) => sh.getRange(r[0], c).setValue(msg));
    bust_("wos");
  });
  return { wo: wo, ok: !/^Failed/.test(msg), msg: msg };
}
function woPush_(wo, lines) {
  const ss = SpreadsheetApp.openById(prodLinkId_()),
    sh = ss.getSheetByName("WO Master");
  if (!sh) throw new Error('The Production sheet has no "WO Master" tab.');
  const tz = ss.getSpreadsheetTimeZone() || BIZ_TZ,
    lc = sh.getLastColumn(),
    hr = 1;
  const hd = sh
      .getRange(hr, 1, 1, lc)
      .getDisplayValues()[0]
      .map((x) => String(x).trim()),
    at = (n) => hd.findIndex((x) => x.toLowerCase() === n.toLowerCase());
  ["WO No", "Product"].forEach((n) => {
    if (at(n) < 0) throw new Error('WO Master has no "' + n + '" column.');
  });
  const n = Math.max(0, sh.getLastRow() - hr),
    data = n ? sh.getRange(hr + 1, 1, n, lc).getValues() : [];
  const toDate = (v) => {
    if (blank_(v)) return "";
    const k = dk_(v);
    if (isNaN(k)) return String(v);
    const y = String(k);
    return Utilities.parseDate(
      y.slice(0, 4) + "-" + y.slice(4, 6) + "-" + y.slice(6),
      tz,
      "yyyy-MM-dd",
    );
  };
  // Only the order details are ours. Job and Stages belong to the Production manager and are never written or cleared here.
  const fill = (r, l) => {
    const set = (nm, v) => {
      const i = at(nm);
      if (i >= 0) r[i] = v;
    };
    set("WO No", wo);
    set("Product", l.product);
    set("Total Qty", l.qty);
    set("Dispatch Date", toDate(l.dispatch));
    set("Priority", l.pri);
    set("Status", /^(on hold|closed|cancelled)$/i.test(l.st) ? l.st : "Open");
    set("Notes", l.notes);
    set("Client", l.client);
    set("Project No", l.project);
    return r;
  }; // accounts statuses stay in this app; Production sees Open
  const ix = [];
  data.forEach((r, i) => {
    if (mk_(r[at("WO No")]) === mk_(wo)) ix.push(i);
  });
  const used = {},
    add = [];
  let upd = 0,
    cancelled = 0;
  lines.forEach((l) => {
    const hit = ix.filter(
      (j) => lc_(data[j][at("Product")]) === lc_(l.product),
    ); // one row per job the manager planned for this product
    if (hit.length)
      hit.forEach((i) => {
        used[i] = 1;
        fill(data[i], l);
        sh.getRange(hr + 1 + i, 1, 1, lc).setValues([data[i]]);
        upd++;
      });
    else
      add.push(
        fill(
          hd.map(() => ""),
          l,
        ),
      );
  });
  ix.filter((i) => !used[i]).forEach((i) => {
    const si = at("Status");
    if (si >= 0 && !/^cancel/i.test(String(data[i][si]))) {
      sh.getRange(hr + 1 + i, si + 1).setValue("Cancelled");
      cancelled++;
    }
  });
  if (add.length) {
    const start = hr + 1 + n;
    if (start + add.length - 1 > sh.getMaxRows())
      sh.insertRowsAfter(sh.getMaxRows(), add.length + 50);
    sh.getRange(start, 1, add.length, lc).setValues(add);
  }
  SpreadsheetApp.flush();
  try {
    woLink_(true);
  } catch (e) {
    /* screens catch up on the next refresh */
  }
  return (
    "Synced " +
    Utilities.formatDate(new Date(), BIZ_TZ, "dd-MMM HH:mm") +
    " (" +
    [
      upd ? upd + " updated" : "",
      add.length ? add.length + " added" : "",
      cancelled ? cancelled + " cancelled" : "",
    ]
      .filter(Boolean)
      .join(", ") +
    ")"
  );
}
/** Work Orders with no BOM yet - shown on the BOM screen for the BOM executive. */
function api_woPending(t) {
  const s = ses_(t);
  if (!can_(s, "prod")) throw new Error("No access.");
  const T = raw_("wos"),
    g = ix_(T),
    B = woBom_(),
    m = {};
  let LK = {};
  try {
    LK = woLink_().wos;
  } catch (e) {
    /* Production not reachable: no PDD */
  } // PDD Shutter comes from the manager's plan
  T.d.forEach((r) => {
    const wo = String(g(r, "WO No")).trim(),
      k = mk_(wo);
    if (
      !wo ||
      B[k] ||
      /^(closed|cancelled)$/i.test(String(g(r, "Status"))) ||
      !designOk_(g(r, "Design"))
    )
      return;
    const o =
      m[k] ||
      (m[k] = {
        wo: wo,
        woDt: g(r, "WO Dt"),
        client: g(r, "Client"),
        project: g(r, "Project No") || wo,
        priority: g(r, "Priority"),
        items: [],
        pdd: "",
        pend: /^pending/i.test(String(g(r, "WO No status") || "")),
      });
    o.items.push({
      product: g(r, "Product"),
      qty: g(r, "Qty"),
      dispatch: g(r, "Dispatch Date"),
    });
    if (!o.drawing && g(r, "Final drawing")) {
      o.drawing = String(g(r, "Final drawing"));
      o.design = String(g(r, "Design") || "");
    }
    if (!o.pdd) {
      const p = (LK[k] || { items: [] }).items.find(
        (i) => /shutter/i.test(i.job) && i.dispatch,
      );
      if (p) o.pdd = p.dispatch;
    }
  });
  return Object.keys(m).map((k) => m[k]);
}
/* ---------- Work order attachments: saved in the shared Jaroi file store (JaroiFiles.gs) ----------
 * TaskFlow Files / Inventory & Purchase / Work Orders / <WO No> - so they also show in the Files window and the Task Manager.
 * The Attachments column keeps one line per file: "name | file id | size". Uploads run after the WO is saved (background). */
const WO_FILE_MAX = 25 * 1048576; // per file (google.script.run carries it as base64)
const woFiles_ = (v) =>
  String(v || "")
    .split("\n")
    .map((l) => {
      const p = l.split(" | ");
      return { name: p[0] || "", id: p[1] || "", size: Number(p[2]) || 0 };
    })
    .filter((x) => x.id);
function woRows_(wo) {
  MEMO_ = {};
  const T = raw_("wos"),
    g = ix_(T);
  return {
    T: T,
    g: g,
    mine: T.d.filter((r) => mk_(g(r, "WO No")) === mk_(wo)),
  };
}
function woSetFiles_(wo, list) {
  return locked_(function () {
    const sh = woSheet_(),
      c = hdrs_(sh).indexOf("Attachments") + 1,
      R = woRows_(wo);
    if (!R.mine.length) throw new Error("WO " + wo + " was not found.");
    const v = list.map((f) => [f.name, f.id, f.size].join(" | ")).join("\n");
    R.mine.forEach((r) => sh.getRange(r[0], c).setValue(v));
    bust_("wos");
  });
}
function api_woFileAdd(t, wo, f, rid) {
  return timed_(rid, () => {
    access_(t, "wos");
    const s = ses_(t);
    wo = String(wo || "").trim();
    f = f || {};
    const C = CacheService.getScriptCache(),
      ck = rid ? "wf_" + String(rid).slice(0, 60) : ""; // a retried request (network blip) must not upload twice
    if (ck) {
      const was = C.get(ck);
      if (was) return JSON.parse(was);
    }
    if (typeof jfSave !== "function")
      throw new Error(
        "JaroiFiles.gs is not in this Apps Script project - add it from the Task Manager (Users > File access).",
      );
    const R = woRows_(wo);
    if (!R.mine.length) throw new Error("Save the work order first.");
    const name = String(f.name || "")
      .replace(/[\\/:*?"<>|]/g, "_")
      .trim()
      .slice(0, 150);
    if (!name) throw new Error("File has no name.");
    const b64 = String(f.data || "");
    if (b64.length * 0.75 > WO_FILE_MAX)
      throw new Error(name + " is too large (max 25 MB).");
    const list = woFiles_(R.g(R.mine[0], "Attachments"));
    if (list.length >= 30)
      throw new Error("A work order can have up to 30 attachments.");
    const r = jfSave(
      "Work Orders/" + wo.replace(/[\\/:*?"<>|]/g, "_"),
      Utilities.newBlob(
        Utilities.base64Decode(b64),
        String(f.mime || "application/octet-stream"),
        name,
      ),
      s.u,
    );
    const now = woFiles_(woRows_(wo).g(woRows_(wo).mine[0], "Attachments"));
    now.push({ name: r.name, id: r.id, size: r.size }); // re-read: another upload may have finished meanwhile
    woSetFiles_(wo, now);
    const out = {
      wo: wo,
      name: r.name,
      id: r.id,
      size: r.size,
      count: now.length,
    };
    if (ck) C.put(ck, JSON.stringify(out), 600);
    return out;
  });
}
/** Opens / downloads an attachment through the app (works for everyone with Work Orders access - no Drive sharing needed). */
function api_woFileGet(t, wo, id) {
  access_(t, "wos");
  const s = ses_(t),
    R = woRows_(String(wo || "").trim());
  if (
    !R.mine.length ||
    !woFiles_(R.g(R.mine[0], "Attachments")).some((x) => x.id === String(id))
  )
    throw new Error("This file is not attached to WO " + wo + ".");
  if (typeof jfGet !== "function")
    throw new Error("JaroiFiles.gs is not in this Apps Script project.");
  return jfGet(String(id), s.u);
}
/** Removes an attachment from the WO; the file goes to the Drive trash (can be restored for 30 days). */
function api_woFileDel(t, wo, id, rid) {
  return timed_(rid, () => {
    access_(t, "wos");
    wo = String(wo || "").trim();
    const R = woRows_(wo);
    if (!R.mine.length) throw new Error("WO " + wo + " was not found.");
    const list = woFiles_(R.g(R.mine[0], "Attachments")),
      hit = list.find((x) => x.id === String(id));
    if (!hit) return { wo: wo, count: list.length };
    try {
      DriveApp.getFileById(hit.id).setTrashed(true);
    } catch (e) {
      /* already gone: just unlink */
    }
    woSetFiles_(
      wo,
      list.filter((x) => x.id !== hit.id),
    );
    return { wo: wo, count: list.length - 1 };
  });
}

/* ---------- Inquiry files (New Project) - accounts see them on the work order ---------- */
function projRowOf_(inq) {
  MEMO_ = {};
  const T = raw_("projects"),
    g = ix_(T);
  const r = T.d.find(
    (x) =>
      String(g(x, "Inquiry ID") || idFor_("projects", x[0])).toUpperCase() ===
      String(inq || "")
        .trim()
        .toUpperCase(),
  );
  return r ? { r: r, g: g, files: woFiles_(g(r, PROJ_FILES)) } : null;
}
function projSetFiles_(inq, list) {
  return locked_(function () {
    const sh = projSheet_();
    let c = headerIndex_(sh, PROJ_FILES);
    if (!c) {
      const w = headerIndex_(sh, "Work Order");
      if (w) {
        sh.insertColumnBefore(w);
        c = w;
      } else c = hdrs_(sh).length + 1;
      sh.getRange(1, c).setValue("Auto");
      sh.getRange(INV_CFG.headerRow, c)
        .setValue(PROJ_FILES)
        .setFontWeight("bold");
      HDR_ = {};
    }
    const P = projRowOf_(inq);
    if (!P) throw new Error("Inquiry " + inq + " was not found.");
    sh.getRange(P.r[0], c).setValue(
      list.map((f) => [f.name, f.id, f.size].join(" | ")).join("\n"),
    );
    bust_("projects");
  });
}
function api_projFileAdd(t, inq, f, rid) {
  return timed_(rid, () => {
    const s = ses_(t);
    if (!can_(s, "projects") && !can_(s, "crm")) throw new Error("No access.");
    f = f || {};
    inq = String(inq || "").trim();
    const C = CacheService.getScriptCache(),
      ck = rid ? "pf_" + String(rid).slice(0, 60) : "";
    if (ck) {
      const was = C.get(ck);
      if (was) return JSON.parse(was);
    }
    if (typeof jfSave !== "function")
      throw new Error("JaroiFiles.gs is not in this Apps Script project.");
    const P = projRowOf_(inq);
    if (!P) throw new Error("Inquiry " + inq + " was not found.");
    const name = String(f.name || "")
      .replace(/[\\/:*?"<>|]/g, "_")
      .trim()
      .slice(0, 150);
    if (!name) throw new Error("File has no name.");
    const b64 = String(f.data || "");
    if (b64.length * 0.75 > WO_FILE_MAX)
      throw new Error(name + " is too large (max 25 MB).");
    if (P.files.length >= 30)
      throw new Error("An inquiry can have up to 30 files.");
    const r = jfSave(
      "Inquiries/" + inq.replace(/[\\/:*?"<>|]/g, "_"),
      Utilities.newBlob(
        Utilities.base64Decode(b64),
        String(f.mime || "application/octet-stream"),
        name,
      ),
      s.u,
    );
    const now = projRowOf_(inq).files;
    now.push({ name: r.name, id: r.id, size: r.size });
    projSetFiles_(inq, now);
    const out = {
      inq: inq,
      name: r.name,
      id: r.id,
      size: r.size,
      count: now.length,
    };
    if (ck) C.put(ck, JSON.stringify(out), 600);
    return out;
  });
}
/** Sales (New Project) and accounts (Work Orders) can both list and open an inquiry's files. */
function projFileAccess_(t) {
  const s = ses_(t);
  if (!["projects", "wos", "crm", "pis"].some((k) => can_(s, k)))
    throw new Error("No access.");
  return s;
} // sales (New Project / CRM), PI team, accounts
function api_projFiles(t, inq) {
  projFileAccess_(t);
  const P = projRowOf_(inq);
  return P ? P.files : [];
}
function api_projFileGet(t, inq, id) {
  const s = projFileAccess_(t),
    P = projRowOf_(inq);
  if (!P || !P.files.some((x) => x.id === String(id)))
    throw new Error("This file is not attached to inquiry " + inq + ".");
  if (typeof jfGet !== "function")
    throw new Error("JaroiFiles.gs is not in this Apps Script project.");
  return jfGet(String(id), s.u);
}
function api_projFileDel(t, inq, id, rid) {
  return timed_(rid, () => {
    const s0 = ses_(t);
    if (!can_(s0, "projects") && !can_(s0, "crm"))
      throw new Error("No access.");
    const P = projRowOf_(inq);
    if (!P) throw new Error("Inquiry " + inq + " was not found.");
    const hit = P.files.find((x) => x.id === String(id));
    if (!hit) return { count: P.files.length };
    try {
      DriveApp.getFileById(hit.id).setTrashed(true);
    } catch (e) {
      /* already gone */
    }
    projSetFiles_(
      inq,
      P.files.filter((x) => x.id !== hit.id),
    );
    return { count: P.files.length - 1 };
  });
}
function api_woSave(t, o, rid) {
  return timed_(rid, () => api_woSave_x_(t, o));
}
function api_woSync(t, wo, rid) {
  return timed_(rid, () => api_woSync_x_(t, wo));
}
