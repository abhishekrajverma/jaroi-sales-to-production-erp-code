/* Production.gs - Production ERP link, BOM to Production, Design, Release.
   Same Apps Script project as Code.gs: all files share one global scope.
   Nothing here runs at load time, so file order does not matter. */
/* =====================================================================
 * LINK TO THE PRODUCTION ERP SHEET (Jaroi_Production_Records)
 * Reads WO Master (one row per WO + job: product, qty, dispatch date, priority, status, stages) and the
 * Production Log (which stage each WO + job reached, and when). Read-only: nothing is ever written there.
 * The result is kept in memory for 20 minutes and refreshed by the 15-minute job, so screens never wait for it.
 * Another sheet can be linked by adding PROD_SHEET_ID in Project Settings > Script properties.
 * ===================================================================== */
const PROD_LINK_ID = "1hzpQkHY_RVae-I0yRCPRkwg50bfJJbkxwysOoBANA5w";
function prodLinkId_() {
  return (
    PropertiesService.getScriptProperties().getProperty("PROD_SHEET_ID") ||
    PROD_LINK_ID
  ).trim();
}
/** A tab of the Production sheet as {h, d} - the header row is found in the first 3 rows by a column it must have. */
function linkTab_(ss, name, need) {
  const sh = ss.getSheetByName(name);
  if (!sh) return null;
  const lr = sh.getLastRow(),
    lc = sh.getLastColumn();
  if (lr < 1 || lc < 1) return null;
  const top = sh.getRange(1, 1, Math.min(3, lr), lc).getDisplayValues();
  const hr = top.findIndex((r) =>
    r.some((x) => String(x).trim().toLowerCase() === need),
  );
  if (hr < 0) return null;
  const h = top[hr].map((x) => String(x).trim()),
    n = lr - hr - 1;
  return {
    h: h,
    d: n > 0 ? sh.getRange(hr + 2, 1, n, lc).getDisplayValues() : [],
  };
}
function woLinkRead_() {
  const ss = SpreadsheetApp.openById(prodLinkId_()),
    W = linkTab_(ss, "WO Master", "wo no"),
    P = linkTab_(ss, "Production Log", "wo no");
  if (!W)
    throw new Error(
      'The Production sheet has no "WO Master" tab with a "WO No" column.',
    );
  const col = (T, n) =>
      T.h.findIndex((x) => x.toLowerCase() === n.toLowerCase()),
    at = (r, i) => (i >= 0 ? String(r[i] == null ? "" : r[i]).trim() : "");
  const w = {
    wo: col(W, "WO No"),
    pr: col(W, "Product"),
    q: col(W, "Total Qty"),
    dd: col(W, "Dispatch Date"),
    pri: col(W, "Priority"),
    st: col(W, "Status"),
    job: col(W, "Job"),
    stg: col(W, "Stages"),
  };
  const wos = {};
  W.d.forEach((r) => {
    const wo = at(r, w.wo);
    if (!wo) return;
    const k = mk_(wo),
      o = wos[k] || (wos[k] = { wo: wo, items: [] });
    o.items.push({
      product: at(r, w.pr),
      job: at(r, w.job),
      qty: at(r, w.q),
      dispatch: at(r, w.dd),
      priority: at(r, w.pri),
      status: at(r, w.st),
      stages: at(r, w.stg)
        .split(">")
        .map((x) => x.trim())
        .filter(Boolean),
      stage: "",
      stageDate: "",
      step: 0,
    });
  });
  if (P) {
    // latest stage per WO + job (a later date wins; same day: the further stage)
    const p = {
      wo: col(P, "Wo No"),
      dt: col(P, "Date"),
      pr: col(P, "Product"),
      job: col(P, "Job"),
      stg: col(P, "Stage"),
    };
    P.d.forEach((r) => {
      const o = wos[mk_(at(r, p.wo))];
      if (!o) return;
      const pr = lc_(at(r, p.pr)),
        stg = at(r, p.stg),
        dk = dk_(at(r, p.dt));
      if (!stg) return;
      const jobs = at(r, p.job)
        .split(",")
        .map((x) => lc_(x))
        .filter(Boolean); // a log row can name two jobs: "Carcuss, Shutter"
      const hits = [];
      if (jobs.length)
        jobs.forEach((j) => {
          const same = o.items.filter((x) => lc_(x.job) === j),
            it =
              same.find((x) => !pr || lc_(x.product) === pr) ||
              (same.length === 1 ? same[0] : null);
          if (it && hits.indexOf(it) < 0) hits.push(it);
        });
      else if (o.items.length === 1) hits.push(o.items[0]);
      hits.forEach((it) => {
        const step = it.stages.findIndex((x) => lc_(x) === lc_(stg)) + 1,
          cur = dk_(it.stageDate);
        if (
          !it.stage ||
          (!isNaN(dk) &&
            (isNaN(cur) || dk > cur || (dk === cur && step > it.step)))
        ) {
          it.stage = stg;
          it.stageDate = at(r, p.dt);
          it.step = step;
        }
      });
    });
  }
  const PJ = linkTab_(ss, "Product & Job Master", "type"),
    products = [],
    jobs = [],
    seqs = {};
  if (PJ) {
    const ti = col(PJ, "Type"),
      ni = col(PJ, "Name");
    PJ.d.forEach((r) => {
      const ty = lc_(at(r, ti)),
        nm = at(r, ni);
      if (!nm) return;
      if (ty === "product" && products.indexOf(nm) < 0) products.push(nm);
      if (ty === "job" && jobs.indexOf(nm) < 0) jobs.push(nm);
    });
  }
  Object.keys(wos).forEach((k) =>
    wos[k].items.forEach((i) => {
      if (i.job && jobs.indexOf(i.job) < 0) jobs.push(i.job);
      if (i.product && products.indexOf(i.product) < 0)
        products.push(i.product);
      const q = i.stages.join(" > ");
      if (q) {
        const a = seqs[lc_(i.job)] || (seqs[lc_(i.job)] = []);
        if (a.indexOf(q) < 0) a.push(q);
      }
    }),
  );
  return {
    at: Utilities.formatDate(new Date(), BIZ_TZ, "dd-MMM-yyyy HH:mm"),
    wos: wos,
    products: products,
    jobs: jobs,
    seqs: seqs,
  };
}
const WOLINK_TTL = 1200;
function woLink_(fresh) {
  let o = fresh ? null : cget_("wol");
  if (!o) {
    o = woLinkRead_();
    cput_("wol", o, WOLINK_TTL);
  }
  return o;
}
/* ---------- BOM -> Production: every published BOM is copied into the Production sheet's "WO BOM" tab ----------
 * One row per BOM line, with the WO details, client, stock status, issued qty and cost, so the Production web app
 * can show what material each WO needs and where it stands. The tab is rewritten as a whole (deleted lines vanish too)
 * and only when something changed (MD5 check), so the 15-minute job costs nothing on a quiet day.
 * Runs after the save has finished (never inside a user's save) and under the document lock, not the script lock. */
const BOM_PUSH_TAB = "WO BOM";
const BOM_PUSH_COLS = [
  "WO#",
  "Project No",
  "WO Dt",
  "PDD Shutter",
  "Material ID",
  "Product",
  "Finish",
  "Thickness",
  "Size",
  "Brand",
  "Code",
  "Stage",
  "Unit",
  "Category",
  "Order Qty",
  "Issued Qty",
  "Available Qty",
  "Stock Check",
  "Action Status",
  "Rate",
  "Amount",
  "WO Status",
  "Created by",
];
function bomPushData_() {
  MEMO_ = {};
  const V = list_("prod"),
    W = raw_("wos"),
    gw = ix_(W),
    cl = {};
  W.d.forEach((r) => {
    const k = mk_(gw(r, "WO No"));
    if (k && !cl[k]) cl[k] = String(gw(r, "Client") || "");
  });
  const at = (n) => V.h.indexOf(n),
    si = at("WO Status"),
    wi = at("WO#");
  const cols = BOM_PUSH_COLS.filter((c) => at(c) >= 0),
    head = ["WO No", "Client"].concat(cols.filter((c) => c !== "WO#"));
  const held = woHeld_();
  const rows = V.d
    .filter(
      (r) =>
        wi >= 0 &&
        String(r[wi + 1]).trim() &&
        !held[mk_(r[wi + 1])] &&
        (si < 0 || /^published$/i.test(String(r[si + 1]))),
    )
    .map((r) => {
      const wo = String(r[wi + 1]).trim();
      return [wo, cl[mk_(wo)] || ""].concat(
        cols
          .filter((c) => c !== "WO#")
          .map((c) => {
            const v = r[at(c) + 1];
            return v == null ? "" : String(v);
          }),
      );
    })
    .sort((a, b) =>
      String(a[0]).localeCompare(String(b[0]), undefined, { numeric: true }),
    );
  return { head: head, rows: rows };
}
function bomPush_(force) {
  const lk = LockService.getDocumentLock();
  if (!lk.tryLock(1000)) {
    CacheService.getScriptCache().put("bomdirty", "1", 3600);
    return { ok: true, queued: true };
  }
  try {
    for (let pass = 0; pass < 2; pass++) {
      // a save that came in during the push is sent straight after
      CacheService.getScriptCache().remove("bomdirty");
      const D = bomPushData_(),
        P = PropertiesService.getScriptProperties();
      const md5 = Utilities.base64Encode(
        Utilities.computeDigest(
          Utilities.DigestAlgorithm.MD5,
          JSON.stringify(D),
        ),
      );
      if (force || P.getProperty("bompush_md5") !== md5) {
        const ss = SpreadsheetApp.openById(prodLinkId_());
        let sh = ss.getSheetByName(BOM_PUSH_TAB);
        if (!sh) {
          sh = ss.insertSheet(BOM_PUSH_TAB);
          sh.setFrozenRows(1);
        }
        const w = D.head.length,
          old = sh.getLastRow(),
          oc = Math.max(sh.getLastColumn(), w);
        if (sh.getMaxColumns() < w)
          sh.insertColumnsAfter(sh.getMaxColumns(), w - sh.getMaxColumns());
        if (D.rows.length + 1 > sh.getMaxRows())
          sh.insertRowsAfter(
            sh.getMaxRows(),
            D.rows.length + 1 - sh.getMaxRows() + 200,
          );
        if (old > 0) sh.getRange(1, 1, old, oc).clearContent();
        sh.getRange(1, 1, 1, w).setValues([D.head]).setFontWeight("bold");
        if (D.rows.length)
          sh.getRange(2, 1, D.rows.length, w)
            .setNumberFormat("@")
            .setValues(D.rows);
        P.setProperty("bompush_md5", md5);
        P.setProperty(
          "bompush_at",
          Utilities.formatDate(new Date(), BIZ_TZ, "dd-MMM-yyyy HH:mm") +
            " (" +
            D.rows.length +
            " lines)",
        );
      }
      if (!CacheService.getScriptCache().get("bomdirty")) break;
    }
    return {
      ok: true,
      at: PropertiesService.getScriptProperties().getProperty("bompush_at"),
    };
  } catch (e) {
    return { ok: false, error: String(e.message || e).slice(0, 200) };
  } finally {
    lk.releaseLock();
  }
}
/* ---------- Design stage: link to the Jaroi Task Manager ----------
 * New WO -> a Design task is created in the Task Manager (InventoryLink.gs there) for the Design lead, tagged WO:<no>.
 * The lead gives it to a designer; when the task is Done the WO goes to the BOM team. Checked every 15 minutes
 * and when someone opens Work Orders / BOM (at most once every 2 minutes for everyone). Screens never wait for it.
 * Turned on by Script properties TM_URL (Task Manager web app /exec link) and TM_KEY (from setupInventoryLink there). */
function tmCfg_() {
  const P = PropertiesService.getScriptProperties();
  return {
    url: String(P.getProperty("TM_URL") || "").trim(),
    key: String(P.getProperty("TM_KEY") || "").trim(),
  };
}
function tmOn_() {
  const c = tmCfg_();
  return !!(c.url && c.key);
}
/** Design column: empty (older WOs, or the link is off), "Sending to design", "Failed: ...", "With <name> - <status>",
 *  "Done - waiting for final approval", "Approved v<n> <date> (<designer>)", "Skipped ...".
 *  Design KPI rule: only "Approved" (the final drawing) or an Admin "Skipped" lets the WO go to the BOM team. */
function designOk_(v) {
  v = String(v == null ? "" : v).trim();
  return !v || /^(approved|skipped)/i.test(v);
}
function tmCall_(body) {
  const c = tmCfg_();
  if (!c.url || !c.key)
    throw new Error("Task Manager link is not set up (TM_URL / TM_KEY).");
  const res = UrlFetchApp.fetch(c.url, {
    method: "post",
    contentType: "application/json",
    payload: JSON.stringify(Object.assign({ key: c.key }, body)),
    muteHttpExceptions: true,
    followRedirects: true,
  });
  let j;
  try {
    j = JSON.parse(res.getContentText());
  } catch (e) {
    throw new Error(
      "Task Manager did not answer (HTTP " +
        res.getResponseCode() +
        ") - is InventoryLink.gs deployed?",
    );
  }
  if (!j.ok) throw new Error(j.error || "Task Manager error.");
  return j.r;
}
/** Writes Design / Design task / Production sync on every row of a WO (inside the lock). */
function woSetDesign_(wo, design, task, drawing) {
  return locked_(function () {
    const sh = woSheet_(),
      hd = hdrs_(sh),
      cD = hd.indexOf("Design") + 1,
      cT = hd.indexOf("Design task") + 1,
      cS = hd.indexOf("Production sync") + 1,
      cF = hd.indexOf("Final drawing") + 1;
    const T = raw_("wos"),
      g = ix_(T);
    T.d
      .filter((r) => mk_(g(r, "WO No")) === mk_(wo))
      .forEach((r) => {
        if (cD && design != null)
          sh.getRange(r[0], cD).setValue(txt_(design, 200));
        if (cT && task != null) sh.getRange(r[0], cT).setValue(txt_(task, 40));
        if (cF && drawing != null)
          sh.getRange(r[0], cF).setValue(String(drawing).slice(0, 2000));
        if (
          cS &&
          designOk_(design) &&
          /^waiting for design/i.test(String(g(r, "Production sync")))
        )
          sh.getRange(r[0], cS).setValue("Waiting for BOM");
      });
    bust_("wos");
  });
}
const tmPartTxt_ = (p) =>
  (p.product || p.id) +
  ": " +
  (p.approved
    ? "approved v" + (p.approved.ver || 1)
    : /cancel/i.test(p.status)
      ? "cancelled"
      : /done/i.test(p.status)
        ? "done, waiting for approval"
        : String(p.status || "not started")
            .replace(/^[^A-Za-z]+/, "")
            .toLowerCase()) +
  (p.assignee ? " (" + p.assignee + ")" : "");
const tmStatusTxt_ = (s) => {
  if (!s) return "Failed: design task not found";
  const parts = Array.isArray(s.parts)
    ? s.parts.filter((p) => p && !/cancel/i.test(p.status))
    : [];
  if (s.approved) {
    const a = s.approved,
      when = fmtDate_(date_(String(a.at || "").slice(0, 10)) || today_());
    if (Array.isArray(a.parts) && a.parts.length)
      return (
        "Approved " +
        when +
        " - all " +
        a.parts.length +
        " product parts (" +
        a.parts
          .map(
            (p) =>
              (p.product || "") +
              (p.ver ? " v" + p.ver : "") +
              (p.designer || p.assignee
                ? " " + (p.designer || p.assignee)
                : ""),
          )
          .join(", ") +
        ")"
      );
    return (
      "Approved v" +
      (a.ver || 1) +
      " " +
      when +
      " (" +
      (a.designer || s.assignee) +
      ")"
    );
  }
  if (/cancel/i.test(s.status) && !parts.length)
    return "Failed: design task " + s.id + " was cancelled";
  if (parts.length) {
    const ok = parts.filter((p) => p.approved).length;
    return (
      "Split by product - " +
      ok +
      " of " +
      parts.length +
      " approved: " +
      parts.map(tmPartTxt_).join("; ")
    );
  }
  if (/cancel/i.test(s.status))
    return "Failed: design task " + s.id + " was cancelled";
  if (/done/i.test(s.status))
    return "Done - waiting for final approval (" + s.assignee + ")";
  return (
    "With " +
    (s.assignee || "nobody") +
    " - " +
    String(s.status).replace(/^[^A-Za-z]+/, "")
  );
};
/** Final drawing column: "v3 | name | url" lines (the approved version's files, or its link). */
const tmDrawing_ = (a) =>
  !a
    ? null
    : Array.isArray(a.parts) && a.parts.length
      ? a.parts
          .map((p) => {
            const v = "v" + (p.ver || a.ver || 1),
              pr = (p.product || "Part") + " - ";
            const fs =
              Array.isArray(p.files) && p.files.length
                ? p.files
                : p.file
                  ? [p.file]
                  : [];
            return fs.length
              ? fs
                  .map(
                    (f) =>
                      v +
                      " | " +
                      pr +
                      (f.name || "Drawing") +
                      " | " +
                      (f.url || ""),
                  )
                  .join("\n")
              : p.link
                ? v + " | " + pr + "Drawing link | " + p.link
                : v + " | " + pr + "(no file attached) | ";
          })
          .join("\n")
      : (a.files && a.files.length
          ? a.files.map(
              (f) => "v" + (a.ver || 1) + " | " + f.name + " | " + f.url,
            )
          : a.link
            ? ["v" + (a.ver || 1) + " | Drawing link | " + a.link]
            : ["v" + (a.ver || 1) + " | (no file attached) | "]
        ).join("\n");
/** Creates the design task of a WO (background, right after the WO is saved; also the retry). */
function woDesign_(wo) {
  MEMO_ = {};
  const T = raw_("wos"),
    g = ix_(T),
    mine = T.d.filter((r) => mk_(g(r, "WO No")) === mk_(wo));
  if (!mine.length) throw new Error("WO " + wo + " was not found.");
  const d0 = String(g(mine[0], "Design") || ""),
    t0 = String(g(mine[0], "Design task") || "");
  if (!String(g(mine[0], "Project No") || "").trim() && !t0)
    return { wo: wo, ok: true, waiting: true, msg: "Waiting for Project No" };
  if (designOk_(d0) && d0) return { wo: wo, ok: true, msg: d0 };
  if (t0 && !/^failed/i.test(d0))
    return { wo: wo, ok: true, msg: d0, task: t0 };
  let msg,
    id = t0;
  try {
    const r = tmCall_({
      a: "create",
      wo: {
        wo: wo,
        label: /^pending/i.test(String(g(mine[0], "WO No status") || ""))
          ? "Project"
          : "WO",
        client: g(mine[0], "Client"),
        project: g(mine[0], "Project No"),
        priority: g(mine[0], "Priority"),
        notes: g(mine[0], "Notes"),
        by: g(mine[0], "Created by"),
        products: mine.map((x) => ({
          product: g(x, "Product"),
          qty: nv_(g(x, "Qty")),
          dispatch: dk_(g(x, "Dispatch Date"))
            ? String(dk_(g(x, "Dispatch Date"))).replace(
                /^(\d{4})(\d\d)(\d\d)$/,
                "$1-$2-$3",
              )
            : "",
        })),
      },
    });
    id = r.id;
    msg = tmStatusTxt_(r);
  } catch (e) {
    msg = "Failed: " + String(e.message || e).slice(0, 160);
  }
  woSetDesign_(wo, msg, id);
  return { wo: wo, ok: !/^failed/i.test(msg), msg: msg, task: id };
}
/** Reads the design status of every WO still in design (one call to the Task Manager for all of them). */
function designSync_(force) {
  if (!tmOn_()) return { off: true };
  const C = CacheService.getScriptCache();
  if (!force && C.get("dsync")) return { skipped: true };
  C.put("dsync", "1", 120);
  MEMO_ = {};
  const T = raw_("wos"),
    g = ix_(T),
    seen = {},
    ask = [],
    retry = [];
  T.d.forEach((r) => {
    const wo = String(g(r, "WO No")).trim(),
      k = mk_(wo),
      d = String(g(r, "Design") || "");
    if (
      !wo ||
      seen[k] ||
      designOk_(d) ||
      /^waiting for project/i.test(d) ||
      /^(closed|cancelled)$/i.test(String(g(r, "Status")))
    )
      return;
    seen[k] = 1;
    if (g(r, "Design task") && !/^failed: design task/i.test(d))
      ask.push({ wo: wo, d: d });
    else retry.push(wo);
  });
  let changed = 0;
  retry.slice(0, 5).forEach((wo) => {
    try {
      woDesign_(wo);
      changed++;
    } catch (e) {
      /* next run */
    }
  });
  if (ask.length) {
    let st;
    try {
      st = tmCall_({ a: "status", wos: ask.map((x) => x.wo) });
    } catch (e) {
      return { error: e.message, changed: changed };
    }
    ask.forEach((x) => {
      const s = st[x.wo],
        txt = tmStatusTxt_(s);
      if (txt !== x.d) {
        woSetDesign_(
          x.wo,
          txt,
          s ? s.id : null,
          s ? tmDrawing_(s.approved) : null,
        );
        changed++;
      }
    });
  }
  return { changed: changed };
}

/** Files button: the Task Manager link (Script property TM_URL) for any signed-in user - only the /exec link, never the key. */
function api_tmUrl(t) {
  ses_(t);
  const u = tmCfg_().url;
  return /^https:\/\/script\.google\.com\/.+\/exec$/.test(u) ? u : "";
}
function api_woDesign(t, wo, rid) {
  return timed_(rid, () => {
    access_(t, "wos");
    return woDesign_(String(wo || "").trim());
  });
}
function api_designSync(t) {
  const s = ses_(t);
  if (!can_(s, "wos") && !can_(s, "prod")) throw new Error("No access.");
  return designSync_(false);
}
/** Admin: this WO needs no design (e.g. a SNAG or repeat order) - it goes straight to the BOM team. */
function api_woDesignSkip(t, wo, rid) {
  return timed_(rid, () => {
    const s = admin_(t);
    wo = String(wo || "").trim();
    woSetDesign_(wo, "Skipped by " + s.u + " " + fmtDate_(today_()), null);
    return { wo: wo, ok: true };
  });
}

/** After a BOM is published: the WO (from Work Orders) goes to the Production WO Master, then the BOM lines to the WO BOM tab.
 *  Runs in the background (browser calls it after the publish has saved). Also used by the 15-minute job to catch up. */
function bomPublished_(wo) {
  const P = list_("prod"),
    wi = P.h.indexOf("WO#") + 1,
    si = P.h.indexOf("WO Status") + 1;
  return P.d.some(
    (r) =>
      mk_(r[wi]) === mk_(wo) && (!si || /^published$/i.test(String(r[si]))),
  );
}
function woRelease_(wo) {
  const T = raw_("wos"),
    g = ix_(T),
    mine = T.d.filter((r) => mk_(g(r, "WO No")) === mk_(wo));
  let out = { wo: wo, inWorkOrders: !!mine.length };
  if (mine.length && !/^synced/i.test(String(g(mine[0], "Production sync")))) {
    if (!designOk_(g(mine[0], "Design"))) out.msg = "Design not done yet";
    else if (/^pending/i.test(String(g(mine[0], "WO No status")))) {
      out.msg = "Waiting for WO No";
      out.needNo = true;
      if (bomPublished_(wo)) woSetSync_(wo, "Waiting for WO No");
    } else if (bomPublished_(wo)) {
      const r = api_woSync_x_(null, wo);
      out.ok = r.ok;
      out.msg = r.msg;
    } else out.msg = "BOM not published yet";
  }
  out.bom = bomPush_(false);
  return out;
}
function woSetSync_(wo, txt) {
  return locked_(function () {
    const sh = woSheet_(),
      c = hdrs_(sh).indexOf("Production sync") + 1,
      R = woRows_(wo);
    if (!c) return;
    R.mine.forEach((r) => sh.getRange(r[0], c).setValue(txt));
    bust_("wos");
  });
}
function api_woRelease(t, wo, rid) {
  return timed_(rid, () => {
    const s = ses_(t);
    if (!can_(s, "prod") && !can_(s, "wos")) throw new Error("No access.");
    return woRelease_(String(wo || "").trim());
  });
}
/** 15-minute job: any WO whose BOM is published but which has not reached Production yet (e.g. Production was unreachable). */
function woReleaseDue_() {
  const T = raw_("wos"),
    g = ix_(T),
    P = list_("prod"),
    wi = P.h.indexOf("WO#") + 1,
    si = P.h.indexOf("WO Status") + 1,
    pub = {},
    done = {};
  P.d.forEach((r) => {
    if (!si || /^published$/i.test(String(r[si]))) pub[mk_(r[wi])] = 1;
  });
  T.d.forEach((r) => {
    const k = mk_(g(r, "WO No")),
      st = String(g(r, "Production sync"));
    if (
      k &&
      !done[k] &&
      pub[k] &&
      designOk_(g(r, "Design")) &&
      !/^pending/i.test(String(g(r, "WO No status"))) &&
      /^(waiting|failed|pending)/i.test(st)
    ) {
      done[k] = 1;
      try {
        api_woSync_x_(null, String(g(r, "WO No")));
      } catch (e) {
        /* next run */
      }
    }
  });
}
/** Called by the browser in the background right after a BOM is published, edited or issued from. */
function api_bomSync(t) {
  const s = ses_(t);
  if (!can_(s, "prod") && !can_(s, "wos")) throw new Error("No access.");
  return bomPush_(false);
}

/** Production WO data for the BOM and Purchase screens. Never breaks the app: a problem comes back as {ok:false}. */
function api_woLink(t, fresh) {
  const s = ses_(t);
  if (!can_(s, "prod") && !can_(s, "pos") && !can_(s, "wos"))
    throw new Error("No access.");
  try {
    const o = woLink_(!!fresh && s.m.indexOf("Admin") >= 0);
    return {
      ok: true,
      at: o.at,
      wos: o.wos,
      products: o.products || [],
      jobs: o.jobs || [],
      seqs: o.seqs || {},
    };
  } catch (e) {
    return { ok: false, error: String(e.message || e) };
  }
}

/** Appends lines for a WO after the last used row: a few range writes, then one lock for the whole block. */
/** Two people editing the same row: the second save is refused instead of silently overwriting the first. */
function changedCheck_(sh, row, names, orig) {
  const hd = hdrs_(sh),
    lc = hd.length,
    rg = sh.getRange(row, 1, 1, lc),
    raw = rg.getValues()[0],
    disp = rg.getDisplayValues()[0];
  const norm = (x) =>
    String(x == null ? "" : x)
      .trim()
      .replace(/\s+/g, " ")
      .toLowerCase();
  const diff = names
    .filter((n) => n in orig)
    .filter((n) => {
      const i = hd.indexOf(n);
      if (i < 0) return false;
      const now = raw[i] instanceof Date ? fmtDate_(raw[i]) : disp[i];
      return norm(now) !== norm(orig[n]);
    });
  if (diff.length)
    throw new Error(
      "CHANGED: Someone else changed this row (" +
        diff.slice(0, 3).join(", ") +
        ") while you were editing. The screen now shows the latest values - please check and edit again.",
    );
}

/** Save one WO with many materials in a single go. */
function api_prodBatch_x_(t, o) {
  access_(t, "prod");
  needX_(t, "prod", "new", "create a new WO");
  const wo = txt_(o.wo, 60),
    lines = Array.isArray(o.lines) ? o.lines : [];
  if (!wo) throw new Error("WO# is required.");
  if (!lines.length) throw new Error("Add at least one material.");
  if (lines.length > 500)
    throw new Error("A maximum of 500 materials can be saved in one WO.");
  const known = new Set(list_("materials").d.map((r) => r[1])),
    seen = {},
    bad = [];
  lines.forEach((l) => {
    const id = String(l.mat || "").trim();
    if (!known.has(id)) bad.push(id + " (not in Materials)");
    else if (
      !(Number(l.qty) > 0) ||
      !isFinite(Number(l.qty)) ||
      Number(l.qty) > 1e9
    )
      bad.push(id + " (qty)");
    else if (seen[id]) bad.push(id + " (duplicate)");
    seen[id] = 1;
  });
  if (bad.length)
    throw new Error("Fix these lines: " + bad.slice(0, 8).join(", "));
  return locked_(function () {
    ensureProd_(true);
    const r = writeLines_(
      SpreadsheetApp.getActive().getSheetByName(INV_CFG.productionSheet),
      {
        wo: wo,
        project: o.project,
        woDt: o.woDt,
        pdd: o.pdd,
        status: "Draft",
        by: ses_(t).u,
      },
      lines,
    );
    bust_("prod");
    return r;
  });
}

/** [[first,last],...] runs of neighbouring row numbers. */
function runs_(rows) {
  const a = rows.slice().sort((x, y) => x - y),
    out = [];
  a.forEach((r) => {
    const l = out[out.length - 1];
    if (l && r === l[1] + 1) l[1] = r;
    else out.push([r, r]);
  });
  return out;
}

/** Edit a saved WO: change qty, header details, remove lines, add materials. Issued lines are protected. */
function api_prodWoSave_x_(t, o) {
  access_(t, "prod");
  needX_(t, "prod", "edit", "edit WOs");
  const me = String(ses_(t).u),
    wo = String(o.wo || "").trim(),
    upd = o.upd || [],
    del = (o.del || []).map(Number),
    add = o.add || [],
    chg = o.chg || [],
    hdr = o.hdr || {};
  if (!wo) throw new Error("WO# is required.");
  const known = new Set(list_("materials").d.map((r) => r[1])),
    bad = [],
    addSeen = {};
  add.forEach((l) => {
    const id = String(l.mat || "").trim();
    if (!known.has(id)) bad.push(id + " (not in Materials)");
    else if (!(Number(l.qty) > 0)) bad.push(id + " (qty)");
    else if (addSeen[id]) bad.push(id + " (duplicate)");
    addSeen[id] = 1;
  });
  upd.forEach((l) => {
    if (!(Number(l.qty) > 0)) bad.push(l.mat + " (qty)");
  });
  if (bad.length)
    throw new Error("Fix these lines: " + bad.slice(0, 8).join(", "));
  return locked_(function () {
    ensureProd_(true);
    const sh = SpreadsheetApp.getActive().getSheetByName(
      INV_CFG.productionSheet,
    );
    const hd = hdrs_(sh).map((x) => x.toLowerCase());
    const col = (n) => hd.indexOf(n.toLowerCase()) + 1,
      idC = col("Material ID"),
      woC = col("WO#"),
      qC = col("Order Qty"),
      isC = col("Issued Qty");
    const f = INV_CFG.firstDataRow,
      nr = Math.max(1, sh.getLastRow() - f + 1),
      rd = (c) => (c ? sh.getRange(f, c, nr, 1).getValues() : null);
    const ids = rd(idC),
      wos = rd(woC),
      iss = rd(isC),
      at = (a, r) => (a ? a[r - f][0] : "");
    const sti = rd(col("WO Status")),
      cbi = rd(col("Created by"));
    let wStatus = "Published",
      wBy = me;
    for (let i = 0; i < wos.length; i++)
      if (
        String(wos[i][0]).trim() === wo &&
        sti &&
        /^draft$/i.test(String(sti[i][0]))
      ) {
        wStatus = "Draft";
        wBy = String(cbi ? cbi[i][0] : "");
        if (!draftMine_(ses_(t), wBy))
          throw new Error("WO " + wo + " was not found."); // a draft: its creator or the BOM team (the draft keeps its creator)
      }
    // the lines must still be what the editor loaded
    upd.forEach((l) => {
      const r = Number(l.row);
      if (
        String(at(wos, r)).trim() !== wo ||
        String(at(ids, r)).trim() !== String(l.mat).trim()
      )
        throw new Error(
          "The sheet changed for " + l.mat + ". Reload the WO and try again.",
        );
      if (Number(l.qty) < (Number(at(iss, r)) || 0))
        throw new Error(
          l.mat +
            ": Order Qty cannot be below the issued qty (" +
            at(iss, r) +
            ").",
        );
    });
    del.forEach((r) => {
      if (String(at(wos, r)).trim() !== wo)
        throw new Error("The sheet changed. Reload the WO and try again.");
      if ((Number(at(iss, r)) || 0) > 0)
        throw new Error(
          String(at(ids, r)) + " is already issued and cannot be removed.",
        );
    });
    const have = new Set(),
      keep = [];
    let existing = 0;
    for (let i = 0; i < ids.length; i++)
      if (String(wos[i][0]).trim() === wo && String(ids[i][0]).trim() !== "") {
        const r = f + i;
        existing++;
        if (del.indexOf(r) < 0) {
          have.add(String(ids[i][0]).trim());
          keep.push(r);
        }
      }
    const dup = add
      .filter((l) => have.has(String(l.mat).trim()))
      .map((l) => l.mat);
    if (dup.length)
      throw new Error("Already in this WO: " + dup.slice(0, 8).join(", "));
    if (existing - del.length + add.length > 500)
      throw new Error("A WO can hold a maximum of 500 materials.");
    // 1) order quantities
    const qmap = {};
    upd.forEach((l) => (qmap[Number(l.row)] = num_(l.qty, "Order Qty")));
    runs_(Object.keys(qmap).map(Number)).forEach((ru) => {
      const v = [];
      for (let r = ru[0]; r <= ru[1]; r++) v.push([qmap[r]]);
      sh.getRange(ru[0], qC, ru[1] - ru[0] + 1, 1).setValues(v);
    });
    // 2) header details applied to every remaining line of the WO
    const hmap = {
      project: ["Project No", (v) => txt_(v, 100)],
      woDt: ["WO Dt", (v) => (v ? date_(v) : "")],
      pdd: ["PDD Shutter", (v) => txt_(v, 100)],
    };
    chg.forEach((k) => {
      const m = hmap[k];
      const c = m && col(m[0]);
      if (!c) return;
      runs_(keep).forEach((ru) => {
        const v = [];
        for (let r = ru[0]; r <= ru[1]; r++) v.push([m[1](hdr[k])]);
        sh.getRange(ru[0], c, ru[1] - ru[0] + 1, 1).setValues(v);
      });
    });
    // 3) removed lines: the rows are deleted, so no blank gaps are left
    if (del.length) dropRows_(sh, del);
    // 4) new materials
    let added = 0;
    if (add.length) {
      writeLines_(
        sh,
        {
          wo: wo,
          project: hdr.project,
          woDt: hdr.woDt,
          pdd: hdr.pdd,
          status: wStatus,
          by: wBy,
        },
        add,
      );
      added = add.length;
    }
    bust_("prod");
    return { updated: upd.length, removed: del.length, added: added };
  });
}

/** Publish a WO: the person who created the draft, or anyone in the BOM team (Admins + BOM creators). Everyone with BOM access then sees it. */
function api_prodPublish_x_(t, wo) {
  access_(t, "prod");
  const me = String(ses_(t).u).toLowerCase();
  wo = String(wo || "").trim();
  if (!wo) throw new Error("WO# is required.");
  return locked_(function () {
    ensureProd_(true);
    const sh = SpreadsheetApp.getActive().getSheetByName(
        INV_CFG.productionSheet,
      ),
      f = INV_CFG.firstDataRow,
      n = Math.max(1, sh.getLastRow() - f + 1);
    const wC = headerIndex_(sh, INV_CFG.woHeader),
      sC = headerIndex_(sh, "WO Status"),
      bC = headerIndex_(sh, "Created by");
    if (!sC) throw new Error("Nothing to publish.");
    const w = sh.getRange(f, wC, n, 1).getValues(),
      st = sh.getRange(f, sC, n, 1).getValues(),
      by = bC ? sh.getRange(f, bC, n, 1).getValues() : null,
      rows = [];
    for (let i = 0; i < n; i++)
      if (String(w[i][0]).trim() === wo && /^draft$/i.test(String(st[i][0]))) {
        if (!by || !draftMine_(ses_(t), by[i][0]))
          throw new Error(
            "Only the person who created WO " +
              wo +
              " or the BOM team can publish it.",
          );
        rows.push(f + i);
      }
    if (!rows.length)
      throw new Error("WO " + wo + " has no draft lines to publish.");
    /* the client's Due now must be clear in Client Accounts (Project No of the BOM, else its WO#) */
    {
      const pC = headerIndex_(sh, "Project No"),
        pj = pC ? String(sh.getRange(rows[0], pC).getValue() || "").trim() : "";
      const Dn = accDueOf_(pj) || (pj ? null : accDueOf_(wo));
      if (Dn && Dn.due > 0.5) {
        bomBlkAdd_({ wo: Dn.wo, bom: wo, by: String(ses_(t).u) });
        throw new Error(
          "DUE|" +
            JSON.stringify({
              wo: Dn.wo,
              bom: wo,
              client: Dn.client,
              due: accInr_(Dn.due),
              stage: Dn.stage,
              sales: Dn.sales,
            }),
        );
      }
    }
    runs_(rows).forEach((ru) =>
      sh
        .getRange(ru[0], sC, ru[1] - ru[0] + 1, 1)
        .setValues(
          Array.from({ length: ru[1] - ru[0] + 1 }, () => ["Published"]),
        ),
    );
    bust_("prod");
    /* a project's BOM: the WO number is given now and written everywhere */
    if (woNeedsNo_(wo)) {
      const no = woGiveNo_(wo, me);
      return { published: rows.length, wo: no, project: wo };
    }
    return { published: rows.length };
  });
}
function api_prodAction(t, row, action, extra, rid) {
  return timed_(rid, () => api_prodAction_x_(t, row, action, extra));
}
function api_prodBatch(t, o, rid) {
  return timed_(rid, () => api_prodBatch_x_(t, o));
}
function api_prodWoSave(t, o, rid) {
  return timed_(rid, () => api_prodWoSave_x_(t, o));
}
function api_prodPublish(t, wo, rid) {
  return timed_(rid, () => api_prodPublish_x_(t, wo));
}
