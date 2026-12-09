/* CRM.gs - Sales CRM: leads -> pipeline -> Won (work order) / Lost.
   Same Apps Script project as Code.gs: all files share one global scope. Nothing here runs at load time.

   Storage (no copy, no migration):
   - Every lead is one row of "New Projects" (Inquiry ID = Lead ID). The CRM adds its own columns at the end (CRM_COLS).
     Old inquiries become leads at once: their Status gives the first Stage. Status stays in step with the Stage,
     so Won = Status "Closed" and the inquiry still reaches the Work Orders screen exactly as before.
   - "CRM Activities": one row per call / WhatsApp / meeting / site visit / note / stage change.
   - "CRM Targets": monthly target per sales person.
   - Stages (name, win probability, days allowed in the stage) are kept in the script property crm_cfg.
   Who sees what: a sales person sees the leads they own (Sales Team Member); Admin and the "See all leads" tick see all. */

const CRM_COLS = [
  "Stage",
  "Stage since",
  "Deal value",
  "Source",
  "Priority",
  "Next follow-up",
  "Next action",
  "Last activity",
  "Expected close",
  "Lost reason",
  "Email",
  "City",
  "Requirement",
  "Created on",
  "Deal flow",
  "Deal flow note",
  "Project No",
];
const CRM_TEXT = [
  "Stage since",
  "Next follow-up",
  "Last activity",
  "Expected close",
  "Created on",
  "Deal value",
]; // kept as plain text (ISO dates sort and never shift time zone)
const CRM_SOURCES = [
  "Walk-in",
  "Referral",
  "Architect / Designer",
  "Builder",
  "Instagram",
  "Facebook",
  "Website",
  "Google",
  "IndiaMART",
  "Exhibition",
  "Existing client",
  "Cold call",
  "Other",
];
const CRM_PRI = ["Hot", "Warm", "Cold"];
const CRM_ACTS = [
  "Call",
  "WhatsApp",
  "Meeting",
  "Site visit",
  "Studio visit",
  "Email",
  "Note",
];
const CRM_REQ = [
  "Furniture",
  "Doors",
  "Kitchen",
  "Wardrobe",
  "Vanity",
  "Full interior",
];
const CRM_LOST = [
  "Price too high",
  "Went with a competitor",
  "Project postponed",
  "Budget not approved",
  "No response",
  "Not our product",
  "Other",
];
const CRM_ACT_SHEET = "CRM Activities",
  CRM_ACT_HEAD = ["Act ID", "Lead ID", "When", "Type", "Note", "By", "Stage"];
const CRM_TGT_SHEET = "CRM Targets",
  CRM_TGT_HEAD = ["Month", "Owner", "Target", "Set by", "Set on"];
/* k: open | won | lost. st: the Status written to New Projects (keeps Work Orders and old reports working). */
const CRM_STAGES0 = [
  { n: "New lead", p: 10, sla: 2, k: "open", st: "Unexplored" },
  { n: "Contacted", p: 20, sla: 5, k: "open", st: "Contacted" },
  { n: "Meeting / Site visit", p: 40, sla: 7, k: "open", st: "Meeting done" },
  {
    n: "Design & quotation",
    p: 60,
    sla: 10,
    k: "open",
    st: "Quotation submitted",
  },
  { n: "Negotiation", p: 80, sla: 10, k: "open", st: "Negotiation" },
  { n: "Won", p: 100, sla: 0, k: "won", st: "Closed" },
  { n: "Lost", p: 0, sla: 0, k: "lost", st: "Not interested" },
];
/* old Status -> stage (inquiries made before the CRM) */
const CRM_FROM_ST = {
  unexplored: "New lead",
  contacted: "Contacted",
  "to share profile": "Contacted",
  "to be followed": "Contacted",
  "meeting fixed": "Meeting / Site visit",
  "meeting done": "Meeting / Site visit",
  "studio visit done": "Meeting / Site visit",
  "more queries": "Design & quotation",
  "quotation submitted": "Design & quotation",
  negotiation: "Negotiation",
  closed: "Won",
  "not interested": "Lost",
};

function crmCfg_() {
  let c = null;
  try {
    c = JSON.parse(
      PropertiesService.getScriptProperties().getProperty("crm_cfg") || "null",
    );
  } catch (e) {
    c = null;
  }
  c = c && typeof c === "object" ? c : {};
  const st =
    Array.isArray(c.stages) && c.stages.length ? c.stages : CRM_STAGES0;
  return {
    stages: st.map((x) => ({
      n: String(x.n),
      p: Number(x.p) || 0,
      sla: Number(x.sla) || 0,
      k: x.k === "won" || x.k === "lost" ? x.k : "open",
      st: String(x.st || ""),
    })),
    hideProj: c.hideProj !== false,
  };
}
const crmNow_ = () =>
  Utilities.formatDate(new Date(), BIZ_TZ, "yyyy-MM-dd HH:mm");
const crmDay_ = () => Utilities.formatDate(new Date(), BIZ_TZ, "yyyy-MM-dd");
const crmPhone_ = (p) =>
  String(p || "")
    .replace(/\D/g, "")
    .slice(-10);
function crmCan_(s) {
  const adm = s.m.indexOf("Admin") >= 0;
  return {
    admin: adm,
    all: adm || canX_(s, "crm", "all"),
    assign: adm || canX_(s, "crm", "assign"),
    targets: adm || canX_(s, "crm", "targets"),
    nw: canNew_(s, "crm"),
    ed: canEdit_(s, "crm"),
    del: adm || s.m.indexOf("Sales.crm.delete") >= 0,
  };
}
/** ISO yyyy-MM-dd[ HH:mm] or '' - what the browser sends for dates and follow-ups. */
function crmIso_(v, withTime) {
  v = String(v == null ? "" : v)
    .trim()
    .replace("T", " ");
  if (!v) return "";
  const m = v.match(/^(\d{4})-(\d{2})-(\d{2})(?: (\d{2}):(\d{2}))?/);
  if (!m) throw new Error("Invalid date: " + v);
  return (
    m[1] +
    "-" +
    m[2] +
    "-" +
    m[3] +
    (withTime && m[4] ? " " + m[4] + ":" + m[5] : "")
  );
}

/* ---------- sheets ---------- */
/** Adds the CRM columns to New Projects once (plain-text format for the date columns). Caller holds the lock. */
function crmEnsure_() {
  const sh = projSheet_(),
    have = hdrs_(sh).map((x) => x.toLowerCase()),
    miss = CRM_COLS.filter((n) => have.indexOf(n.toLowerCase()) < 0);
  if (miss.length) {
    const at = have.length + 1;
    if (sh.getMaxColumns() < at + miss.length - 1)
      sh.insertColumnsAfter(
        sh.getMaxColumns(),
        at + miss.length - 1 - sh.getMaxColumns(),
      );
    sh.getRange(1, at, 1, miss.length).setValues([miss.map(() => "CRM")]);
    sh.getRange(INV_CFG.headerRow, at, 1, miss.length)
      .setValues([miss])
      .setFontWeight("bold");
    miss.forEach((n, i) => {
      if (CRM_TEXT.indexOf(n) >= 0)
        sh.getRange(1, at + i, sh.getMaxRows(), 1).setNumberFormat("@");
    });
    HDR_ = {};
  }
  return sh;
}
function crmSheet_(name, head) {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    sh.getRange(1, 1, 1, head.length).setValues([head]).setFontWeight("bold");
    sh.setFrozenRows(1);
    sh.getRange(1, 1, sh.getMaxRows(), head.length).setNumberFormat("@");
  }
  return sh;
}
/** Activities / targets: read once, cached until the next CRM save (bust_('crm') changes the generation). */
function crmTable_(name, head) {
  const ck = "crm_" + name.replace(/\W/g, "") + "_" + gen_(["crm"]),
    c = CacheService.getScriptCache();
  try {
    const hit = c.get(ck);
    if (hit) return JSON.parse(hit);
  } catch (e) {
    /* ignore */
  }
  const sh = SpreadsheetApp.getActive().getSheetByName(name);
  let d = [];
  if (sh && sh.getLastRow() > 1) {
    const v = sh
        .getRange(
          1,
          1,
          sh.getLastRow(),
          Math.max(sh.getLastColumn(), head.length),
        )
        .getDisplayValues(),
      H = v[0].map(String);
    d = v
      .slice(1)
      .map((r, i) => {
        const o = { _r: i + 2 };
        head.forEach((n) => {
          const k = H.indexOf(n);
          o[n] = k >= 0 ? r[k] : "";
        });
        return o;
      })
      .filter((o) => o[head[0]] || o[head[1]]);
  }
  try {
    const j = JSON.stringify(d);
    if (j.length < 95000) c.put(ck, j, 21600);
  } catch (e) {
    /* too big for one cache entry: read again next time */
  }
  return d;
}

/* ---------- leads ---------- */
function crmStageOf_(g, r, C) {
  const v = String(g(r, "Stage")).trim(),
    hit = C.stages.find((x) => x.n.toLowerCase() === v.toLowerCase());
  if (hit) return hit.n;
  const f = CRM_FROM_ST[String(g(r, "Status")).trim().toLowerCase()],
    h2 = f && C.stages.find((x) => x.n === f);
  if (h2) return h2.n;
  if (/^closed$/i.test(String(g(r, "Status")).trim())) {
    const w = C.stages.find((x) => x.k === "won");
    if (w) return w.n;
  }
  return C.stages[0].n;
}
function crmPis_() {
  const P = raw_("pis"),
    g = ix_(P),
    by = {};
  P.d.forEach((r) => {
    const inq = String(g(r, "Inquiry ID")).trim().toUpperCase();
    if (!inq) return;
    const o = {
      pi: String(g(r, "PI No")),
      st: String(g(r, "Status")),
      v: Number(g(r, "Version")) || 1,
      grand: Number(String(g(r, "Grand total")).replace(/[^\d.-]/g, "")) || 0,
      dt: String(g(r, "PI Dt")),
    };
    (by[inq] = by[inq] || []).push(o);
  });
  return by;
}
function crmLead_(r, g, C, pis) {
  const id = String(
      g(r, "Inquiry ID") || idFor_("projects", r[0]),
    ).toUpperCase(),
    stage = crmStageOf_(g, r, C);
  const pl = (pis[id] || []).filter((x) => !/cancel/i.test(x.st)),
    best = pl.reduce(
      (a, x) =>
        !a || (/accepted/i.test(x.st) && !/accepted/i.test(a.st)) ? x : a,
      null,
    );
  const own = Number(String(g(r, "Deal value")).replace(/[^\d.-]/g, "")) || 0;
  /* a lead closed from the old Status column has no "Stage since": use its last activity (else created) date, so the win counts in its month */
  const since =
    String(g(r, "Stage since")).trim() ||
    String(g(r, "Last activity")).slice(0, 10).trim() ||
    String(g(r, "Created on")).slice(0, 10).trim();
  return {
    id: id,
    row: r[0],
    client: String(g(r, "Client Name")),
    phone: String(g(r, "Phone#")),
    email: String(g(r, "Email")),
    city: String(g(r, "City")),
    src: String(g(r, "Source")),
    pri: String(g(r, "Priority")),
    req: String(g(r, "Requirement")),
    ind: String(g(r, "Industry vertical")),
    owner: String(g(r, PROJ_BY)),
    stage: stage,
    since: since,
    value: best && best.grand > 0 ? best.grand : own,
    own: own,
    pi: best ? best.pi : "",
    pis: pl.length,
    close: String(g(r, "Expected close")),
    month: String(g(r, "Expected Order Closure month")),
    next: String(g(r, "Next follow-up")),
    nact: String(g(r, "Next action")),
    last: String(g(r, "Last activity")),
    lost: String(g(r, "Lost reason")),
    created: String(g(r, "Created on")),
    wo: String(g(r, "Work Order")),
    proj: String(g(r, "Project No") || "").trim(),
    qno: String(g(r, "Quotation#")),
    status: String(g(r, "Status")),
    flow: String(g(r, "Deal flow")),
    fnote: String(g(r, "Deal flow note")),
    piv: best ? best.v : 0,
    pist: best ? best.st : "",
  };
}
function crmUsers_() {
  const sh = usersSheet_();
  if (!sh) return [];
  return sh
    .getDataRange()
    .getValues()
    .slice(1)
    .filter((r) => r[0] && String(r[4]).toLowerCase() !== "no")
    .map((r) => ({
      u: String(r[0]),
      m: String(r[3])
        .split(",")
        .map((x) => x.trim()),
    }))
    .filter(
      (x) =>
        x.m.indexOf("Admin") >= 0 ||
        x.m.indexOf("Sales") >= 0 ||
        x.m.indexOf("Sales.crm") >= 0 ||
        x.m.indexOf("Sales.projects") >= 0,
    )
    .map((x) => x.u);
}
/** Everything the CRM screens need, for the leads this person may see. */
function api_crmData_x_(t) {
  access_(t, "crm");
  const s = ses_(t),
    C = crmCfg_(),
    can = crmCan_(s),
    me = lc_(s.u);
  const T = raw_("projects"),
    g = ix_(T),
    pis = crmPis_();
  const leads = T.d
    .filter((r) => String(g(r, "Client Name")).trim())
    .map((r) => crmLead_(r, g, C, pis))
    .filter((l) => can.all || lc_(l.owner) === me);
  const tg = crmTable_(CRM_TGT_SHEET, CRM_TGT_HEAD)
    .map((x) => ({
      m: x["Month"],
      o: x["Owner"],
      v: Number(String(x["Target"]).replace(/[^\d.-]/g, "")) || 0,
    }))
    .filter((x) => can.all || lc_(x.o) === me);
  /* activity of the last 45 days for the charts: [day, user, type] (calls, WhatsApp, meetings, site visits ... not stage changes) */
  const from = Utilities.formatDate(
      new Date(Date.now() - 45 * 864e5),
      BIZ_TZ,
      "yyyy-MM-dd",
    ),
    mine = {};
  leads.forEach((l) => (mine[l.id] = 1));
  const acts = crmTable_(CRM_ACT_SHEET, CRM_ACT_HEAD)
    .filter(
      (a) =>
        String(a["When"]).slice(0, 10) >= from &&
        CRM_ACTS.indexOf(a["Type"]) >= 0 &&
        (can.all || mine[String(a["Lead ID"]).toUpperCase()]),
    )
    .map((a) => [String(a["When"]).slice(0, 10), String(a["By"]), a["Type"]]);
  return {
    me: s.u,
    can: can,
    stages: C.stages,
    acts: acts,
    hideProj: C.hideProj,
    leads: leads,
    targets: tg,
    users: can.all || can.assign ? crmUsers_() : [s.u],
    lists: {
      src: CRM_SOURCES,
      pri: CRM_PRI,
      acts: CRM_ACTS,
      req: CRM_REQ,
      lost: CRM_LOST,
      ind: crmIndList_(),
    },
    today: crmDay_(),
    now: crmNow_(),
  };
}
function crmIndList_() {
  const d = colDefs_("projects").find((c) => c.n === "Industry vertical");
  return d && d.o ? String(d.o).split("|") : [];
}
/** One lead with its history and PIs (the side panel). */
function api_crmLead_x_(t, id) {
  access_(t, "crm");
  const s = ses_(t),
    C = crmCfg_(),
    can = crmCan_(s),
    L = crmFind_(id);
  if (!can.all && lc_(L.lead.owner) !== lc_(s.u))
    throw new Error("This lead belongs to " + L.lead.owner + ".");
  const acts = crmTable_(CRM_ACT_SHEET, CRM_ACT_HEAD)
    .filter((a) => String(a["Lead ID"]).toUpperCase() === L.lead.id)
    .map((a) => ({
      id: a["Act ID"],
      when: a["When"],
      type: a["Type"],
      note: a["Note"],
      by: a["By"],
      stage: a["Stage"],
    }))
    .sort((a, b) => (a.when < b.when ? 1 : -1));
  const pis = (crmPis_()[L.lead.id] || []).sort((a, b) =>
    a.pi < b.pi ? 1 : -1,
  );
  return { lead: L.lead, acts: acts, pis: pis };
}
function crmFind_(id) {
  MEMO_ = {};
  const C = crmCfg_(),
    T = raw_("projects"),
    g = ix_(T),
    k = String(id || "")
      .trim()
      .toUpperCase();
  const r = T.d.find(
    (x) =>
      String(g(x, "Inquiry ID") || idFor_("projects", x[0])).toUpperCase() ===
      k,
  );
  if (!r)
    throw new Error(
      "Lead " + id + " was not found - it may have been deleted.",
    );
  return { r: r, g: g, C: C, lead: crmLead_(r, g, C, crmPis_()) };
}
/** Write named cells of one row: the CRM block in one call when it is contiguous, other cells one by one. */
function crmPut_(sh, row, vals) {
  const h = hdrs_(sh),
    idx = (n) =>
      h.findIndex((x) => x.toLowerCase() === String(n).toLowerCase()) + 1,
    ks = Object.keys(vals).filter((n) => idx(n));
  const blk = ks.filter((n) => CRM_COLS.indexOf(n) >= 0),
    rest = ks.filter((n) => CRM_COLS.indexOf(n) < 0);
  if (blk.length) {
    const cs = blk.map(idx),
      a = Math.min.apply(null, cs),
      b = Math.max.apply(null, cs);
    if (b - a + 1 <= CRM_COLS.length + 2) {
      const cur = sh.getRange(row, a, 1, b - a + 1).getValues()[0];
      blk.forEach((n) => (cur[idx(n) - a] = vals[n]));
      sh.getRange(row, a, 1, b - a + 1).setValues([cur]);
    } else blk.forEach((n) => sh.getRange(row, idx(n)).setValue(vals[n]));
  }
  rest.forEach((n) => sh.getRange(row, idx(n)).setValue(vals[n]));
}
function crmLog_(lead, type, note, by, stage) {
  const sh = crmSheet_(CRM_ACT_SHEET, CRM_ACT_HEAD),
    r = sh.getLastRow() + 1,
    n =
      Number(
        PropertiesService.getScriptProperties().getProperty("seq_crmact"),
      ) || 0;
  PropertiesService.getScriptProperties().setProperty(
    "seq_crmact",
    String(n + 1),
  );
  sh.getRange(r, 1, 1, CRM_ACT_HEAD.length)
    .setNumberFormat("@")
    .setValues([
      [
        "ACT-" + String(n + 1).padStart(6, "0"),
        lead,
        crmNow_(),
        type,
        txt_(note, 1000),
        by,
        stage || "",
      ],
    ]);
}
function crmStageCheck_(C, name) {
  const x = C.stages.find((s) => s.n === name);
  if (!x) throw new Error("Unknown stage: " + name);
  return x;
}

/** New lead or edit of one. A new phone that is already on a lead comes back as {dup} unless o.force. */
function api_crmSave_x_(t, o) {
  access_(t, "crm");
  const s = ses_(t),
    can = crmCan_(s);
  o = o || {};
  const id = String(o.id || "").trim();
  needNE_(t, "crm", !!id);
  const client = txt_(o.client, 120).toUpperCase(),
    phone = txt_(o.phone, 30);
  if (!client) throw new Error("Client name is required.");
  if (!id && !phone)
    throw new Error(
      "Phone is required - the team calls and WhatsApps from it.",
    );
  const v = {};
  const put = (n, x) => {
    if (x !== undefined) v[n] = x;
  };
  put("Client Name", client);
  put("Phone#", phone);
  put("Email", txt_(o.email, 120));
  put("City", txt_(o.city, 60).toUpperCase());
  if (o.src != null)
    put(
      "Source",
      CRM_SOURCES.indexOf(o.src) >= 0 || !o.src ? o.src : txt_(o.src, 40),
    );
  if (o.pri != null) {
    if (o.pri && CRM_PRI.indexOf(o.pri) < 0)
      throw new Error("Priority must be Hot, Warm or Cold.");
    put("Priority", o.pri);
  }
  if (o.req != null)
    put(
      "Requirement",
      []
        .concat(o.req)
        .filter((x) => CRM_REQ.indexOf(x) >= 0)
        .join(", "),
    );
  if (o.ind != null) put("Industry vertical", txt_(o.ind, 60));
  if (o.value != null) {
    const n =
      String(o.value).trim() === ""
        ? ""
        : num_(String(o.value).replace(/,/g, ""), "Deal value");
    if (n !== "" && n < 0) throw new Error("Deal value cannot be negative.");
    put("Deal value", n === "" ? "" : String(n));
  }
  if (o.close != null) put("Expected close", crmIso_(o.close));
  if (o.next != null) put("Next follow-up", crmIso_(o.next, true));
  if (o.nact != null) put("Next action", txt_(o.nact, 200));
  return locked_(() => {
    const sh = crmEnsure_(),
      C = crmCfg_();
    if (!id) {
      const T = raw_("projects"),
        g = ix_(T),
        p10 = crmPhone_(phone);
      if (p10.length >= 8 && !o.force) {
        const hit = T.d.find((r) => crmPhone_(g(r, "Phone#")) === p10);
        if (hit)
          return {
            dup: {
              id: String(g(hit, "Inquiry ID") || idFor_("projects", hit[0])),
              client: String(g(hit, "Client Name")),
              owner: String(g(hit, PROJ_BY)),
              stage: crmStageOf_(g, hit, C),
            },
          };
      }
      const owner = can.assign && o.owner ? String(o.owner) : s.u,
        st0 = C.stages.find((x) => x.k === "open") || C.stages[0];
      const row = nextEmptyRow_(sh, "Client Name"),
        nid = nextIds_("projects", 1)[0];
      v["Inquiry ID"] = nid;
      v[PROJ_BY] = owner;
      v["Stage"] = st0.n;
      v["Stage since"] = crmDay_();
      v["Status"] = st0.st || "Unexplored";
      v["Created on"] = crmDay_();
      v["Last activity"] = crmNow_();
      if (row > sh.getMaxRows()) sh.insertRowsAfter(sh.getMaxRows(), 50);
      crmPut_(sh, row, v);
      crmLog_(
        nid,
        "Created",
        txt_(o.note, 1000) ||
          "Lead added" + (v["Source"] ? " (" + v["Source"] + ")" : ""),
        s.u,
        st0.n,
      );
      bust_(["projects", "crm"]);
      return { id: nid, created: true };
    }
    const L = crmFind_(id);
    if (!can.all && lc_(L.lead.owner) !== lc_(s.u))
      throw new Error("This lead belongs to " + L.lead.owner + ".");
    if (o.owner != null && lc_(o.owner) !== lc_(L.lead.owner)) {
      if (!can.assign)
        throw new Error(
          'You cannot hand a lead to someone else. Ask the Admin to tick "Assign leads".',
        );
      v[PROJ_BY] = String(o.owner);
    }
    crmPut_(sh, L.r[0], v);
    if (v[PROJ_BY])
      crmLog_(
        L.lead.id,
        "Assigned",
        "Handed to " + v[PROJ_BY],
        s.u,
        L.lead.stage,
      );
    bust_(["projects", "crm"]);
    return { id: L.lead.id };
  });
}
/** Move a lead to another stage (Kanban drop or the stage bar). Lost needs a reason. */
function api_crmStage_x_(t, id, stage, o) {
  access_(t, "crm");
  const s = ses_(t),
    can = crmCan_(s);
  o = o || {};
  needNE_(t, "crm", true);
  return locked_(() => {
    const sh = crmEnsure_(),
      L = crmFind_(id),
      C = L.C,
      to = crmStageCheck_(C, String(stage));
    if (!can.all && lc_(L.lead.owner) !== lc_(s.u))
      throw new Error("This lead belongs to " + L.lead.owner + ".");
    if (to.n === L.lead.stage)
      return { id: L.lead.id, stage: to.n, same: true };
    if (L.lead.wo && to.k !== "won")
      throw new Error(
        "Lead " +
          L.lead.id +
          " already has work order " +
          L.lead.wo +
          " - it stays Won.",
      );
    if (to.k === "lost" && !String(o.reason || "").trim())
      throw new Error("Pick why the deal was lost.");
    const v = {
      Stage: to.n,
      "Stage since": crmDay_(),
      "Last activity": crmNow_(),
    };
    if (to.st) v["Status"] = to.st;
    v["Lost reason"] = to.k === "lost" ? txt_(o.reason, 120) : "";
    if (to.k !== "open") {
      v["Next follow-up"] = "";
      v["Next action"] = "";
    }
    crmPut_(sh, L.r[0], v);
    crmLog_(
      L.lead.id,
      "Stage",
      L.lead.stage +
        " -> " +
        to.n +
        (to.k === "lost" ? " (" + txt_(o.reason, 120) + ")" : "") +
        (o.note ? " - " + txt_(o.note, 500) : ""),
      s.u,
      to.n,
    );
    bust_(["projects", "crm"]);
    return { id: L.lead.id, stage: to.n, won: to.k === "won" };
  });
}
/** Log a call / WhatsApp / meeting ... and set (or clear) the next follow-up in the same step. */
function api_crmLog_x_(t, id, o) {
  access_(t, "crm");
  const s = ses_(t),
    can = crmCan_(s);
  o = o || {};
  const type = CRM_ACTS.indexOf(o.type) >= 0 ? o.type : "Note",
    note = txt_(o.note, 1000);
  if (!note && type === "Note") throw new Error("Write the note first.");
  const next = o.next == null ? null : crmIso_(o.next, true);
  return locked_(() => {
    const sh = crmEnsure_(),
      L = crmFind_(id);
    if (!can.all && lc_(L.lead.owner) !== lc_(s.u))
      throw new Error("This lead belongs to " + L.lead.owner + ".");
    const v = { "Last activity": crmNow_() };
    if (next !== null) {
      v["Next follow-up"] = next;
      v["Next action"] = next ? txt_(o.nact, 200) : "";
    }
    crmPut_(sh, L.r[0], v);
    crmLog_(L.lead.id, type, note || type, s.u, L.lead.stage);
    bust_(["projects", "crm"]);
    return { id: L.lead.id, next: next };
  });
}
/** Only the next follow-up (snooze / reschedule from the Follow-ups list). */
function api_crmFollow_x_(t, id, next, nact) {
  access_(t, "crm");
  const s = ses_(t),
    can = crmCan_(s),
    nx = crmIso_(next, true);
  return locked_(() => {
    const sh = crmEnsure_(),
      L = crmFind_(id);
    if (!can.all && lc_(L.lead.owner) !== lc_(s.u))
      throw new Error("This lead belongs to " + L.lead.owner + ".");
    const v = { "Next follow-up": nx };
    if (nact != null) v["Next action"] = txt_(nact, 200);
    crmPut_(sh, L.r[0], v);
    bust_(["projects", "crm"]);
    return { id: L.lead.id, next: nx };
  });
}
function api_crmTarget_x_(t, month, owner, amount) {
  access_(t, "crm");
  const s = ses_(t),
    can = crmCan_(s);
  if (!can.targets)
    throw new Error(
      'Only the Admin or someone with the "Set targets" tick can set targets.',
    );
  const m = String(month || "").trim();
  if (!/^\d{4}-\d{2}$/.test(m)) throw new Error("Pick the month.");
  const a =
    String(amount).trim() === ""
      ? 0
      : num_(String(amount).replace(/,/g, ""), "Target");
  if (a < 0) throw new Error("Target cannot be negative.");
  return locked_(() => {
    const sh = crmSheet_(CRM_TGT_SHEET, CRM_TGT_HEAD),
      have = crmTable_(CRM_TGT_SHEET, CRM_TGT_HEAD).find(
        (x) => x["Month"] === m && lc_(x["Owner"]) === lc_(owner),
      );
    const row = have ? have._r : sh.getLastRow() + 1;
    sh.getRange(row, 1, 1, CRM_TGT_HEAD.length)
      .setNumberFormat("@")
      .setValues([[m, String(owner), String(a), s.u, crmNow_()]]);
    bust_(["crm"]);
    return { month: m, owner: owner, target: a };
  });
}
/** Admin: stages (name, probability, days allowed) and whether the old Projects screen stays in the menu. */
function api_crmCfg_x_(t, o) {
  const s = ses_(t);
  if (s.m.indexOf("Admin") < 0)
    throw new Error("Only an Admin can change the CRM settings.");
  o = o || {};
  const C = crmCfg_(),
    out = { stages: C.stages, hideProj: C.hideProj };
  if (Array.isArray(o.stages)) {
    const st = o.stages
      .map((x) => ({
        n: txt_(x.n, 40),
        p: Math.max(0, Math.min(100, Number(x.p) || 0)),
        sla: Math.max(0, Math.min(365, Number(x.sla) || 0)),
        k: x.k === "won" || x.k === "lost" ? x.k : "open",
        st: txt_(x.st, 40),
      }))
      .filter((x) => x.n);
    if (!st.some((x) => x.k === "open"))
      throw new Error("Keep at least one open stage.");
    if (
      st.filter((x) => x.k === "won").length !== 1 ||
      st.filter((x) => x.k === "lost").length !== 1
    )
      throw new Error("Keep exactly one Won and one Lost stage.");
    const names = st.map((x) => x.n.toLowerCase());
    if (names.some((n, i) => names.indexOf(n) !== i))
      throw new Error("Two stages have the same name.");
    st.forEach((x) => {
      if (x.k === "won") x.st = "Closed";
      if (!x.st) x.st = x.k === "lost" ? "Not interested" : "Contacted";
    });
    out.stages = st;
  }
  if (o.hideProj != null) out.hideProj = !!o.hideProj;
  PropertiesService.getScriptProperties().setProperty(
    "crm_cfg",
    JSON.stringify(out),
  );
  bust_(["crm", "projects"]);
  return out;
}
/** Delete a lead that never reached a work order (its activities go too). */
function api_crmDel_x_(t, id) {
  access_(t, "crm");
  const s = ses_(t),
    can = crmCan_(s);
  if (!can.del)
    throw new Error(
      'You cannot delete leads. Ask the Admin to tick "Delete" for Sales CRM.',
    );
  return locked_(() => {
    const sh = projSheet_(),
      L = crmFind_(id);
    if (L.lead.wo)
      throw new Error(
        "Lead " +
          L.lead.id +
          " has work order " +
          L.lead.wo +
          " - it cannot be deleted.",
      );
    if (L.lead.pis)
      throw new Error(
        "Lead " +
          L.lead.id +
          " has " +
          L.lead.pis +
          " PI(s) - cancel or delete them first.",
      );
    dropRows_(sh, [L.r[0]]);
    const as = SpreadsheetApp.getActive().getSheetByName(CRM_ACT_SHEET);
    if (as) {
      const rows = crmTable_(CRM_ACT_SHEET, CRM_ACT_HEAD)
        .filter((a) => String(a["Lead ID"]).toUpperCase() === L.lead.id)
        .map((a) => a._r);
      if (rows.length) dropRows_(as, rows);
    }
    bust_(["projects", "crm"]);
    return { id: L.lead.id, deleted: true };
  });
}
/** Called after a PI is saved: the lead moves on to the quotation stage (never back) and the PI shows in its history. */
function crmPiSaved_(inq, pi, ver, by) {
  try {
    if (!inq || !SH.crm) return;
    locked_(() => {
      const sh = crmEnsure_(),
        L = crmFind_(inq),
        C = L.C,
        cur = C.stages.findIndex((x) => x.n === L.lead.stage),
        q = C.stages.findIndex((x) => /quot/i.test(x.n) && x.k === "open");
      const v = { "Last activity": crmNow_() };
      /* deal flow: a PI made (or a new version) for an open lead goes back to sales as "PI ready" */
      const fl = L.lead.flow;
      if (
        !L.lead.wo &&
        C.stages[cur] &&
        (C.stages[cur].k === "open" ||
          [CRM_FLOW.REQ, CRM_FLOW.CHG, CRM_FLOW.READY, CRM_FLOW.SENT].indexOf(
            fl,
          ) >= 0) &&
        [CRM_FLOW.ADV, CRM_FLOW.PROJ].indexOf(fl) < 0
      ) {
        v["Deal flow"] = CRM_FLOW.READY;
        v["Deal flow note"] = "";
      }
      if (q >= 0 && cur >= 0 && cur < q && C.stages[cur].k === "open") {
        v["Stage"] = C.stages[q].n;
        v["Stage since"] = crmDay_();
        if (C.stages[q].st) v["Status"] = C.stages[q].st;
      }
      crmPut_(sh, L.r[0], v);
      crmLog_(
        L.lead.id,
        "PI",
        "PI " +
          pi +
          (ver > 1 ? " v" + ver : "") +
          " saved" +
          (v["Deal flow"] ? " - ready for sales to send" : "") +
          (v["Stage"] ? " - moved to " + v["Stage"] : ""),
        by,
        v["Stage"] || L.lead.stage,
      );
      bust_(["projects", "crm"]);
    });
  } catch (e) {
    /* the PI is saved; the CRM note is a bonus */
  }
}

function api_crmData(t, rid) {
  return timed_(rid, () => api_crmData_x_(t));
}
function api_crmLead(t, id, rid) {
  return timed_(rid, () => api_crmLead_x_(t, id));
}
function api_crmSave(t, o, rid) {
  return timed_(rid, () => api_crmSave_x_(t, o));
}
function api_crmStage(t, id, stage, o, rid) {
  return timed_(rid, () => api_crmStage_x_(t, id, stage, o));
}
function api_crmLog(t, id, o, rid) {
  return timed_(rid, () => api_crmLog_x_(t, id, o));
}
function api_crmFollow(t, id, next, nact, rid) {
  return timed_(rid, () => api_crmFollow_x_(t, id, next, nact));
}
function api_crmTarget(t, month, owner, amount, rid) {
  return timed_(rid, () => api_crmTarget_x_(t, month, owner, amount));
}
function api_crmCfg(t, o, rid) {
  return timed_(rid, () => api_crmCfg_x_(t, o));
}
function api_crmDel(t, id, rid) {
  return timed_(rid, () => api_crmDel_x_(t, id));
}

/* =====================================================================
 * DEAL FLOW: lead -> PI team -> client (v1, v2 ... until accepted) -> Won -> Accounts (advance) -> Project No -> Design
 * Kept in two columns of New Projects: "Deal flow" (where the deal is) and "Deal flow note" (what sales asked for).
 *   PI requested       sales ticked "Make a PI" (lead must be Contacted or later)     -> PI team inbox (PI screen)
 *   PI ready           the PI team saved a PI / a new version for the lead            -> back to sales
 *   Sent to client     sales sent it (the PI status becomes "Sent to client")
 *   Changes requested  client wants changes: sales writes them                        -> PI team inbox again (next save = v2, v3 ...)
 *   Waiting for advance client confirmed: PI Accepted, lead Won                       -> Accounts inbox (Client Accounts)
 *   Project issued     accounts confirmed the advance: Project No given, account made, design task sent to the Design lead
 * ===================================================================== */
const CRM_FLOW = {
  REQ: "PI requested",
  READY: "PI ready",
  SENT: "Sent to client",
  CHG: "Changes requested",
  ADV: "Waiting for advance",
  PROJ: "Project issued",
};
/** Status of the current PI (inside the caller's lock). */
function piStatusSet_(pi, st) {
  const sh = piSheet_(),
    h = hdrs_(sh),
    f = INV_CFG.firstDataRow,
    n = sh.getLastRow() - f + 1,
    c = h.indexOf("PI No") + 1,
    sc = h.indexOf("Status") + 1;
  if (n < 1 || !c || !sc) throw new Error("PI " + pi + " was not found.");
  const v = sh.getRange(f, c, n, 1).getDisplayValues(),
    k = v.findIndex((x) => String(x[0]).trim() === String(pi).trim());
  if (k < 0)
    throw new Error("PI " + pi + " was not found - it may have been deleted.");
  sh.getRange(f + k, sc).setValue(st);
}
function crmMine_(s, can, L) {
  if (!can.all && lc_(L.lead.owner) !== lc_(s.u))
    throw new Error("This lead belongs to " + L.lead.owner + ".");
}
/** Sales: "Make a PI" - the request goes to the PI team. */
function api_crmPiReq_x_(t, id, note) {
  access_(t, "crm");
  const s = ses_(t),
    can = crmCan_(s);
  needNE_(t, "crm", true);
  note = txt_(note, 500);
  return locked_(() => {
    const sh = crmEnsure_(),
      L = crmFind_(id),
      C = L.C,
      i = C.stages.findIndex((x) => x.n === L.lead.stage),
      st = C.stages[i];
    crmMine_(s, can, L);
    if (!st || st.k !== "open")
      throw new Error(
        "Lead " +
          L.lead.id +
          " is " +
          L.lead.stage +
          " - a PI can be asked for open leads only.",
      );
    if ([CRM_FLOW.REQ, CRM_FLOW.CHG].indexOf(L.lead.flow) >= 0)
      throw new Error("The PI team already has this request.");
    crmPut_(sh, L.r[0], {
      "Deal flow": CRM_FLOW.REQ,
      "Deal flow note": note,
      "Last activity": crmNow_(),
    });
    crmLog_(
      L.lead.id,
      "PI request",
      "PI asked from the PI team" + (note ? ": " + note : ""),
      s.u,
      L.lead.stage,
    );
    bust_(["projects", "crm"]);
    return { id: L.lead.id, flow: CRM_FLOW.REQ };
  });
}
/** Sales: sent / changes / confirm / withdraw. */
function api_crmPiFlow_x_(t, id, act, note) {
  access_(t, "crm");
  const s = ses_(t),
    can = crmCan_(s);
  needNE_(t, "crm", true);
  note = txt_(note, 500);
  return locked_(() => {
    const sh = crmEnsure_(),
      L = crmFind_(id),
      C = L.C,
      l = L.lead,
      fl = l.flow,
      v = { "Last activity": crmNow_() };
    crmMine_(s, can, L);
    if (l.wo)
      throw new Error("Lead " + l.id + " already has project " + l.wo + ".");
    let msg;
    if (act === "sent") {
      if (!l.pi) throw new Error("There is no PI for this lead yet.");
      if ([CRM_FLOW.READY, ""].indexOf(fl) < 0 && fl !== CRM_FLOW.SENT)
        throw new Error(
          "The PI is " + fl.toLowerCase() + " - it cannot be sent now.",
        );
      if (l.pist !== "Accepted") piStatusSet_(l.pi, "Sent to client");
      v["Deal flow"] = CRM_FLOW.SENT;
      v["Deal flow note"] = note;
      msg =
        "PI " +
        l.pi +
        " v" +
        (l.piv || 1) +
        " sent to the client" +
        (note ? " - " + note : "");
    } else if (act === "changes") {
      if ([CRM_FLOW.SENT, CRM_FLOW.READY].indexOf(fl) < 0)
        throw new Error("Send the PI to the client first.");
      if (!note)
        throw new Error(
          "Write what the client wants to change - the PI team makes the next version from it.",
        );
      if (l.pist !== "Sent to client" && l.pist !== "Accepted")
        piStatusSet_(l.pi, "Sent to client"); // so the PI team's next save keeps this copy and makes v+1
      v["Deal flow"] = CRM_FLOW.CHG;
      v["Deal flow note"] = note;
      msg =
        "Client wants changes in PI " +
        l.pi +
        " v" +
        (l.piv || 1) +
        ": " +
        note;
    } else if (act === "confirm") {
      if (!l.pi) throw new Error("There is no PI for this lead yet.");
      if ([CRM_FLOW.SENT, CRM_FLOW.READY].indexOf(fl) < 0)
        throw new Error(
          fl === CRM_FLOW.CHG
            ? "The PI team is still making the next version."
            : "Send the PI to the client first.",
        );
      const won = C.stages.find((x) => x.k === "won");
      piStatusSet_(l.pi, "Accepted");
      Object.assign(v, {
        Stage: won.n,
        "Stage since": crmDay_(),
        Status: won.st || "Closed",
        "Next follow-up": "",
        "Next action": "",
        "Lost reason": "",
        "Deal value": String(l.value || l.own || ""),
        "Deal flow": CRM_FLOW.ADV,
        "Deal flow note": note,
      });
      msg =
        "Client confirmed PI " +
        l.pi +
        " v" +
        (l.piv || 1) +
        " - deal Won, sent to Accounts for the advance" +
        (note ? " - " + note : "");
      if (l.stage !== won.n)
        crmLog_(l.id, "Stage", l.stage + " -> " + won.n, s.u, won.n);
    } else if (act === "cancel") {
      /* client said no: the PI is Cancelled (only Sales CRM can do this); a deal already marked Won goes to Lost */
      if (!l.pi) throw new Error("There is no PI for this lead yet.");
      if (fl === CRM_FLOW.PROJ)
        throw new Error("The project is already issued.");
      piStatusSet_(l.pi, "Cancelled");
      v["Deal flow"] = "";
      v["Deal flow note"] = note
        ? "Cancelled: " + note
        : "PI cancelled by the client";
      const lost = C.stages.find((x) => x.k === "lost"),
        st0 = C.stages.find((x) => x.n === l.stage) || {};
      if (st0.k === "won" && lost) {
        Object.assign(v, {
          Stage: lost.n,
          "Stage since": crmDay_(),
          Status: lost.st || "Not interested",
          "Lost reason": note || "PI cancelled by the client",
          "Next follow-up": "",
        });
        crmLog_(l.id, "Stage", l.stage + " -> " + lost.n, s.u, lost.n);
      }
      msg =
        "Client cancelled PI " +
        l.pi +
        " v" +
        (l.piv || 1) +
        (note ? " - " + note : "");
    } else if (act === "withdraw") {
      if ([CRM_FLOW.REQ, CRM_FLOW.CHG].indexOf(fl) < 0)
        throw new Error("There is no open PI request.");
      v["Deal flow"] = l.pi ? CRM_FLOW.READY : "";
      v["Deal flow note"] = "";
      msg = "PI request withdrawn";
    } else throw new Error("Unknown step.");
    crmPut_(sh, L.r[0], v);
    crmLog_(l.id, "PI", msg, s.u, v["Stage"] || l.stage);
    bust_(["projects", "crm", "pis"]);
    return { id: l.id, flow: v["Deal flow"] };
  });
}
/** PI team inbox: leads waiting for a PI (new or the next version). */
function api_piReqs_x_(t) {
  access_(t, "pis");
  /* ready-made answer: rebuilt only when the CRM / project rows / PIs change (their generation stamps), so opening the
     PI module answers from the cache in milliseconds instead of reading the sheets again */
  const G = ["projects", "crm", "pis"],
    k0 = "pirq:" + gen_(G),
    hit = cget_(k0);
  if (hit && hit.l) return hit.l;
  MEMO_ = {};
  if (crmWonToPi_()) MEMO_ = {};
  const out = piReqsBuild_(),
    k1 = "pirq:" + gen_(G);
  try {
    cput_(k1, { l: out }, 21600);
  } catch (e) {
    /* too big for the cache: answer anyway */
  }
  return out;
}
function piReqsBuild_() {
  const C = crmCfg_(),
    T = raw_("projects"),
    g = ix_(T),
    pis = crmPis_();
  return T.d
    .filter(
      (r) =>
        [CRM_FLOW.REQ, CRM_FLOW.CHG].indexOf(
          String(g(r, "Deal flow")).trim(),
        ) >= 0,
    )
    .map((r) =>
      Object.assign(crmLead_(r, g, C, pis), {
        files: woFiles_(g(r, PROJ_FILES)).map((f) => ({
          name: f.name,
          id: f.id,
          size: f.size,
        })),
      }),
    )
    .map((l) => ({
      id: l.id,
      client: l.client,
      phone: l.phone,
      city: l.city,
      req: l.req,
      owner: l.owner,
      flow: l.flow,
      note: l.fnote,
      pi: l.pi,
      ver: l.piv,
      last: l.last,
      value: l.own,
      files: l.files,
    }))
    .sort((a, b) => (a.last < b.last ? -1 : 1));
}
/** Accounts inbox: won deals waiting for the advance (also older Won leads that never got a project). */
function crmWonWaiting_() {
  if (crmWonToPi_()) MEMO_ = {};
  const C = crmCfg_(),
    T = raw_("projects"),
    g = ix_(T),
    pis = crmPis_(),
    P = raw_("pis"),
    gp = ix_(P),
    tot = {};
  P.d.forEach((r) => {
    const pi = String(gp(r, "PI No")).trim(),
      grand = nv_(gp(r, "Grand total")),
      tax = nv_(gp(r, "Taxes")),
      mw = String(gp(r, "Millworks") || "");
    let pv = null;
    try {
      pv = JSON.parse(String(gp(r, "Product values") || "") || "null");
    } catch (e) {
      pv = null;
    }
    tot[pi] = {
      r: r,
      amt: r2_(grand - tax) || nv_(gp(r, "Total amount")),
      grand: grand,
      type: String(gp(r, "PI type") || "").replace(
        /Kitchen/,
        "Millworks" + (mw ? " (" + mw + ")" : ""),
      ),
      site: String(gp(r, "Site") || ""),
      term: String(gp(r, "Payment terms") || ""),
      pv: pv,
    };
  });
  return T.d
    .filter(
      (r) =>
        String(g(r, "Client Name")).trim() &&
        !String(g(r, "Work Order")).trim(),
    )
    .map((r) => crmLead_(r, g, C, pis))
    .filter((l) => l.flow === CRM_FLOW.ADV)
    .map((l) => {
      const p = tot[l.pi] || {};
      let pv = p.pv;
      if (!pv && p.r) {
        try {
          const ch = JSON.parse(String(gp(p.r, "Charges") || "{}")),
            ln = JSON.parse(String(gp(p.r, "Lines") || "[]")),
            K = /^Kitchen$/.test(String(gp(p.r, "PI type")).trim());
          pv = piPv_(ln, K ? ch : ch.kc, p.amt);
        } catch (e) {
          pv = null;
        }
      }
      return {
        id: l.id,
        client: l.client,
        phone: l.phone,
        city: l.city,
        owner: l.owner,
        pi: l.pi,
        ver: l.piv,
        type: p.type || l.req,
        site: p.site || l.city,
        amt: p.amt || l.own,
        grand: p.grand || l.value,
        since: l.since,
        note: l.fnote,
        flow: l.flow,
        term: p.term || "",
        prods: (pv && pv.p) || [],
        add: pv ? pv.add : 0,
        disc: pv ? pv.disc : 0,
      };
    });
}
/** Deals marked Won without going through the PI (older ones, or moved to Won by hand): a confirmed PI -> Accounts; otherwise -> the PI team first.
 *  Runs when Accounts or the PI team open their inbox; writes only when such a deal exists. */
function crmWonToPi_() {
  const C = crmCfg_(),
    T = raw_("projects"),
    g = ix_(T),
    pis = crmPis_(),
    wonN = (C.stages.find((x) => x.k === "won") || {}).n;
  if (!wonN) return 0;
  const todo = T.d
    .filter(
      (r) =>
        String(g(r, "Client Name")).trim() &&
        !String(g(r, "Work Order")).trim() &&
        !String(g(r, "Deal flow")).trim(),
    )
    .map((r) => crmLead_(r, g, C, pis))
    .filter((l) => l.stage === wonN);
  if (!todo.length) return 0;
  return locked_(() => {
    const sh = crmEnsure_();
    let n = 0;
    todo.forEach((l0) => {
      const L = crmFind_(l0.id);
      if (!L || !L.lead || L.lead.flow || L.lead.wo || L.lead.stage !== wonN)
        return;
      const ok = L.lead.pi && L.lead.pist === "Accepted";
      crmPut_(sh, L.r[0], {
        "Deal flow": ok ? CRM_FLOW.ADV : CRM_FLOW.REQ,
        "Deal flow note": ok
          ? ""
          : "Won earlier - make the PI; once the client confirms it in Sales CRM the deal goes to Accounts",
      });
      crmLog_(
        L.lead.id,
        "PI",
        ok
          ? "Won with confirmed PI " +
              L.lead.pi +
              " - sent to Accounts for the advance"
          : "Won without a PI - sent to the PI team",
        "System",
        L.lead.stage,
      );
      n++;
    });
    if (n) bust_(["projects", "crm"]);
    return n;
  });
}
function api_crmPiReq(t, id, note, rid) {
  return timed_(rid, () => api_crmPiReq_x_(t, id, note));
}
function api_crmPiFlow(t, id, act, note, rid) {
  return timed_(rid, () => api_crmPiFlow_x_(t, id, act, note));
}
function api_piReqs(t) {
  return api_piReqs_x_(t);
}

/* ---------- Sales people photos for the CRM (avatars) ----------
 * Photos live in Users > Photo (small data-URL images). They are NOT sent with every CRM refresh: the browser asks once with the
 * version it already has; the server answers "same" (a few bytes) or sends the photos once, and the browser keeps tiny thumbnails. */
function api_crmPhotos(t, have) {
  access_(t, "crm");
  const sh = usersSheet_();
  if (!sh) return { v: "0", same: 1 };
  const names = crmUsers_().map((u) => String(u).toLowerCase()),
    p = {};
  sh.getDataRange()
    .getValues()
    .slice(1)
    .forEach((r) => {
      const u = String(r[0] || "").trim(),
        ph = String(r[5] || "");
      if (
        u &&
        names.indexOf(u.toLowerCase()) >= 0 &&
        /^data:image\/(jpeg|png|webp);base64,/.test(ph)
      )
        p[u.toLowerCase()] = ph;
    });
  const sig = Object.keys(p)
    .sort()
    .map((k) => k + ":" + p[k].length + ":" + p[k].slice(-24))
    .join("|");
  const v = Utilities.base64EncodeWebSafe(
    Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, sig),
  ).slice(0, 16);
  return v === have ? { v: v, same: 1 } : { v: v, p: p };
}
