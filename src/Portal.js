/* Portal.gs - Client order tracking.
   Clients open  <web app link>?client  and log in with their Project No (or WO No) + the mobile number on the account.
   They see: project status, 6 stages (Order Booked > In Design > In Production > In Transit > In Installation > Completed)
   with completed / expected dates, and their payments (paid / due / total, payment schedule, payment history).
   Stages fill in by themselves from the app (WO date, design approval, BOM sent to Production, dispatch / installation
   payment stages marked in Accounts). The team can set expected dates, mark a stage, or add a note in "Client Tracking".
   Fast: the client page is a small separate page (ClientUI.html), one server call, cached per project until anything changes.
   Same Apps Script project as Code.gs: all files share one global scope. Nothing here runs at load time. */
const CT_HEAD = [
  "WO No",
  "Stages",
  "Status note",
  "Message",
  "Updated by",
  "Updated on",
  "Drawings",
];
const CT_FILE_MAX = 25 * 1048576,
  CT_FILES = 40; // per order: drawings shared with the client for review
const CT_STAGES = [
  { k: "book", n: "Order Booked" },
  { k: "design", n: "In Design" },
  { k: "prod", n: "In Production" },
  { k: "transit", n: "In Transit" },
  { k: "install", n: "In Installation" },
  { k: "done", n: "Project Completed" },
];
const CT_TRIES = 8; // wrong logins per Project No in 15 minutes before it waits

function ctSheet_() {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName(SH.ctrack.s);
  if (!sh) {
    sh = ss.insertSheet(SH.ctrack.s);
    sh.getRange(1, 1, 1, CT_HEAD.length).setValues([
      CT_HEAD.map(
        () =>
          "Client tracking - stage dates and notes set by the team (made in the web app)",
      ),
    ]);
    sh.getRange(INV_CFG.headerRow, 1, 1, CT_HEAD.length)
      .setValues([CT_HEAD])
      .setFontWeight("bold");
    sh.setFrozenRows(INV_CFG.headerRow);
    HDR_ = {};
  }
  return sh;
}
function ctList_(v) {
  try {
    const a = JSON.parse(String(v || "[]"));
    return Array.isArray(a) ? a : [];
  } catch (e) {
    return [];
  }
}
function ctJson_(v) {
  try {
    const o = JSON.parse(String(v || ""));
    return o && typeof o === "object" ? o : {};
  } catch (e) {
    return {};
  }
}
/** Team settings per WO: { WO: {row, st: {stageKey: {s, exp, dt, note}}, status, msg, by, on} } */
function ctManual_() {
  if (MEMO_.ct) return MEMO_.ct;
  const T = raw_("ctrack"),
    g = ix_(T),
    out = {};
  T.d.forEach((r) => {
    const w = lc_(g(r, "WO No"));
    if (w)
      out[w] = {
        row: r[0],
        st: ctJson_(g(r, "Stages")),
        status: String(g(r, "Status note") || ""),
        msg: String(g(r, "Message") || ""),
        by: String(g(r, "Updated by") || ""),
        on: g(r, "Updated on"),
        dr: ctList_(g(r, "Drawings")),
      };
  });
  return (MEMO_.ct = out);
}
function ctWoRows_() {
  if (MEMO_.ctw) return MEMO_.ctw;
  const out = {};
  try {
    const W = raw_("wos"),
      g = ix_(W);
    W.d.forEach((r) => {
      const w = lc_(g(r, "WO No"));
      if (w) (out[w] = out[w] || []).push({ g: (n) => g(r, n) });
    });
  } catch (e) {
    /* no WO sheet */
  }
  return (MEMO_.ctw = out);
}
const ctYmd_ = (d) =>
  d.getFullYear() +
  "-" +
  ("0" + (d.getMonth() + 1)).slice(-2) +
  "-" +
  ("0" + d.getDate()).slice(-2);
const ctD_ = (v) => {
  const d = date_(v);
  return d ? fmtDate_(d) : "";
};
const ctDigits_ = (v) =>
  String(v || "")
    .split(/[,\/;|&]| or /i)
    .map((x) => x.replace(/\D/g, ""))
    .filter((x) => x.length >= 10)
    .map((x) => x.slice(-10));

/** The 6 stages of one account: automatic from the app, then the team's settings on top. */
function ctStages_(a) {
  const W = ctWoRows_()[lc_(a.wo)] || [],
    w0 = W[0] ? W[0].g : () => "",
    man = ctManual_()[lc_(a.wo)] || { st: {} },
    ms = a.stages || [];
  const hit = (re) => {
    const x = ms.find((s) => re.test(s.l) && s.on);
    return x ? ctD_(x.on) || String(x.on) : "";
  };
  const woSt = String(w0("Status") || ""),
    disp = hit(/dispatch/i),
    inst = hit(/install/i);
  const auto = {
    book: { done: true, dt: ctD_(a.woDt || w0("WO Dt")) },
    design: {
      done: W.length ? W.some((r) => designOk_(r.g("Design"))) : false,
    },
    prod: {
      started: W.some(
        (r) =>
          /^synced/i.test(String(r.g("Production sync") || "")) ||
          nv_(r.g("BOM lines")) > 0,
      ),
    },
    transit: { started: !!disp, dt0: disp, exp: ctD_(w0("Dispatch Date")) },
    install: { done: !!inst, dt: inst },
    done: { done: !!inst || /^closed$/i.test(woSt), dt: inst },
  };
  if (auto.transit.started) auto.prod.done = true;
  if (auto.install.done) auto.transit.done = true;
  const st = CT_STAGES.map((x) => {
    const A = auto[x.k] || {},
      M = man.st[x.k] || {};
    let done = !!A.done,
      dt = A.dt || "",
      exp = M.exp ? ctD_(M.exp) : A.exp || "";
    if (M.s === "done") {
      done = true;
      if (M.dt) dt = ctD_(M.dt);
    } else if (M.s === "todo" || M.s === "active") done = false;
    if (done && M.dt) dt = ctD_(M.dt);
    return {
      k: x.k,
      n: x.n,
      done: done,
      dt: done ? dt : "",
      exp: done ? "" : exp,
      note: String(M.note || ""),
      man: M.s || "",
    };
  });
  for (let i = st.length - 1; i > 0; i--)
    if (st[i].done && !st[i - 1].done && !(man.st[st[i - 1].k] || {}).s)
      st[i - 1].done = true; // a later stage done -> the earlier ones too
  const cur = st.findIndex((x) => !x.done);
  st.forEach(
    (x, i) => (x.state = x.done ? "done" : i === cur ? "active" : "todo"),
  );
  const cancelled = /^cancel/i.test(woSt),
    hold = /^on hold$/i.test(woSt);
  const status =
    man.status ||
    (cancelled
      ? "Cancelled"
      : hold
        ? "On hold"
        : cur < 0
          ? "Completed"
          : st[cur].n);
  return {
    stages: st,
    cur: cur,
    status: status,
    tone:
      cancelled || /cancel/i.test(man.status)
        ? "bad"
        : hold || /hold/i.test(man.status)
          ? "warn"
          : cur < 0
            ? "ok"
            : "info",
    msg: man.msg,
    upd: man.on ? ctD_(man.on) : "",
  };
}
function ctPhones_(a) {
  const W = ctWoRows_()[lc_(a.wo)] || [];
  return ctDigits_(
    [a.phone].concat(W.map((r) => r.g("Phone#"))).join(","),
  ).filter((x, i, A) => A.indexOf(x) === i);
}
function ctProj_(a) {
  const W = ctWoRows_()[lc_(a.wo)] || [];
  const p = W.map((r) => String(r.g("Project No") || "").trim()).find(Boolean);
  return (
    p ||
    (/^project /i.test(a.site) ? a.site.replace(/^project /i, "").trim() : "")
  );
}

/* ---------- staff screen: Client Tracking ---------- */
function ctView_() {
  const L = accAll_().list,
    h = [
      "WO No",
      "Project No",
      "Client",
      "Mobile",
      "Stage",
      "Status",
      "Next date",
      "Drawings",
      "Paid",
      "Due",
      "Total",
      "Paid %",
      "Updated",
      "Action",
    ],
    d = [],
    M = ctManual_();
  L.forEach((a) => {
    const s = ctStages_(a),
      c = a.c,
      cur = s.cur < 0 ? null : s.stages[s.cur],
      ph = ctPhones_(a);
    const dr = (M[lc_(a.wo)] || {}).dr || [],
      dk = (n) => dr.filter((x) => x.st === n).length;
    d.push([
      a.row,
      a.wo,
      ctProj_(a),
      a.client,
      ph.length ? ph.join(", ") : "No mobile",
      s.cur < 0 ? "Project Completed" : cur.n,
      s.status,
      cur ? cur.exp || "" : "",
      dr.length
        ? [
            dr.length,
            dk("Pending"),
            dk("Approved"),
            dk("Changes requested"),
            dr.filter((x) => x.seen === false).length,
          ].join("|")
        : "",
      c.rcv,
      c.bal,
      c.total,
      c.pct,
      s.upd,
      a.wo,
    ]);
  });
  return { h: h, d: d.reverse() };
}
function ctCan_(s) {
  return { edit: canX_(s, "ctrack", "edit"), admin: s.m.indexOf("Admin") >= 0 };
}
/** One account for the team's update pop-up: automatic stages + what the team has set. */
function api_ctGet(t, wo) {
  access_(t, "ctrack");
  const s = ses_(t),
    a = accAll_().list.find((x) => lc_(x.wo) === lc_(wo));
  if (!a)
    throw new Error(
      "Account " + wo + " not found (Accounts > Client Accounts).",
    );
  const m = ctManual_()[lc_(a.wo)] || { st: {} },
    S = ctStages_(a);
  return {
    wo: a.wo,
    proj: ctProj_(a),
    client: a.client,
    phones: ctPhones_(a),
    stages: S.stages,
    status: S.status,
    man: m.st,
    statusNote: m.status || "",
    msg: m.msg || "",
    by: m.by || "",
    on: m.on ? ctD_(m.on) : "",
    can: ctCan_(s),
    link: ctLink_(),
    cfg: ctCfg_(),
    drawings: (m.dr || []).map(ctDrOut_),
  };
}
/** Team saves stage settings for one WO. st = {key: {s:'' | 'active' | 'done' | 'todo', exp, dt, note}} */
function api_ctSave_x_(t, wo, st, statusNote, msg) {
  needX_(t, "ctrack", "edit", "update client tracking");
  const s = ses_(t),
    a = accAll_().list.find((x) => lc_(x.wo) === lc_(wo));
  if (!a) throw new Error("Account " + wo + " not found.");
  const clean = {};
  CT_STAGES.forEach((x) => {
    const v = (st || {})[x.k] || {},
      o = {};
    if (["active", "done", "todo"].indexOf(v.s) >= 0) o.s = v.s;
    ["exp", "dt"].forEach((f) => {
      if (!blank_(v[f])) {
        const d = date_(v[f]);
        if (!d) throw new Error(x.n + ": the date is not valid.");
        o[f] =
          d.getFullYear() +
          "-" +
          ("0" + (d.getMonth() + 1)).slice(-2) +
          "-" +
          ("0" + d.getDate()).slice(-2);
      }
    });
    if (!blank_(v.note)) o.note = txt_(v.note, 300);
    if (Object.keys(o).length) clean[x.k] = o;
  });
  return locked_(() => {
    const sh = ctSheet_(),
      hd = hdrs_(sh).map((x) => x.toLowerCase()),
      m = ctManual_()[lc_(a.wo)],
      row = m ? m.row : nextEmptyRow_(sh, "WO No");
    if (row > sh.getMaxRows()) sh.insertRowsAfter(sh.getMaxRows(), 50);
    const v = m
        ? sh.getRange(row, 1, 1, hd.length).getValues()[0]
        : hd.map(() => ""),
      put = (n, x) => {
        const c = hd.indexOf(n.toLowerCase());
        if (c >= 0) v[c] = x;
      }; // keeps the Drawings column
    put("WO No", a.wo);
    put("Stages", JSON.stringify(clean));
    put("Status note", txt_(statusNote, 80));
    put("Message", txt_(msg, 500));
    put("Updated by", String(s.u));
    put("Updated on", new Date());
    sh.getRange(row, 1, 1, hd.length).setValues([v]);
    bust_(["ctrack"]);
    return { wo: a.wo };
  });
}
function api_ctSave(t, wo, st, statusNote, msg, rid) {
  return timed_(rid, () => api_ctSave_x_(t, wo, st, statusNote, msg));
}

/* ---------- settings: company contact shown to clients ---------- */
function ctCfg_() {
  let c = {};
  try {
    c = JSON.parse(
      PropertiesService.getScriptProperties().getProperty("PORTAL_CFG") || "{}",
    );
  } catch (e) {
    c = {};
  }
  return {
    phone: c.phone || "",
    wa: c.wa || "",
    email: c.email || "",
    note: c.note || "",
  };
}
function api_ctCfg(t, c) {
  const s = ses_(t);
  access_(t, "ctrack");
  if (c != null) {
    if (s.m.indexOf("Admin") < 0)
      throw new Error("Only an Admin can change this.");
    const o = {
      phone: txt_(c.phone, 40),
      wa: String(c.wa || "")
        .replace(/\D/g, "")
        .slice(0, 15),
      email: txt_(c.email, 80),
      note: txt_(c.note, 200),
    };
    PropertiesService.getScriptProperties().setProperty(
      "PORTAL_CFG",
      JSON.stringify(o),
    );
    bust_(["ctrack"]);
  }
  return { cfg: ctCfg_(), link: ctLink_() };
}
function ctLink_() {
  let u = "";
  try {
    u = ScriptApp.getService().getUrl();
  } catch (e) {
    u = "";
  }
  return u ? u + "?client" : "";
}

/* ---------- the client page ---------- */
/** Code.gs doGet sends ?client here: a small page of its own (fast on a phone). */
function portalPage_() {
  return HtmlService.createHtmlOutputFromFile("ClientUI")
    .setTitle("Jaroi - Track your order")
    .addMetaTag(
      "viewport",
      "width=device-width, initial-scale=1, viewport-fit=cover",
    )
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.DEFAULT);
}
function ctSecret_() {
  const p = PropertiesService.getScriptProperties();
  let k = p.getProperty("PORTAL_KEY");
  if (!k) {
    k = Utilities.getUuid() + Utilities.getUuid();
    p.setProperty("PORTAL_KEY", k);
  }
  return k;
}
function ctSign_(s) {
  return Utilities.base64EncodeWebSafe(
    Utilities.computeHmacSha256Signature(s, ctSecret_()),
  ).slice(0, 24);
}
/* ---------- drawings shared with the client for review ---------- */
function ctDrOut_(x) {
  return {
    id: x.id,
    title: x.title || x.name,
    name: x.name,
    size: x.size,
    mime: x.mime,
    on: x.on ? ctD_(x.on) : "",
    by: x.by || "",
    st: x.st || "Pending",
    cmt: x.cmt || "",
    rOn: x.rOn ? ctD_(x.rOn) : "",
    seen: x.seen !== false,
  };
}
/** Change the drawings list of one WO inside the lock (makes its tracking row if there is none yet). */
function ctDrWrite_(wo, fn) {
  const sh = ctSheet_(),
    hd = hdrs_(sh).map((x) => x.toLowerCase()),
    cD = hd.indexOf("drawings"),
    cW = hd.indexOf("wo no");
  if (cD < 0)
    throw new Error('The Client Tracking sheet needs a "Drawings" column.');
  MEMO_ = {};
  HDR_ = {};
  const m = ctManual_()[lc_(wo)];
  let row = m ? m.row : 0;
  if (!row) {
    row = nextEmptyRow_(sh, "WO No");
    if (row > sh.getMaxRows()) sh.insertRowsAfter(sh.getMaxRows(), 50);
    sh.getRange(row, cW + 1).setValue(wo);
  }
  const list = ctList_(sh.getRange(row, cD + 1).getValue()),
    out = fn(list);
  sh.getRange(row, cD + 1).setValue(JSON.stringify(list));
  bust_(["ctrack"]);
  return out;
}
function api_ctFileAdd(t, wo, f, rid) {
  return timed_(rid, () => {
    needX_(t, "ctrack", "edit", "share drawings with clients");
    const s = ses_(t),
      a = accAll_().list.find((x) => lc_(x.wo) === lc_(wo));
    if (!a) throw new Error("Account " + wo + " not found.");
    const C = CacheService.getScriptCache(),
      ck = rid ? "ctfa_" + String(rid).slice(0, 60) : "";
    if (ck) {
      const was = C.get(ck);
      if (was) return JSON.parse(was);
    } // a retried upload must not save twice
    if (typeof jfSave !== "function")
      throw new Error(
        "JaroiFiles.gs is not in this Apps Script project - add it from the Task Manager (Users > File access).",
      );
    f = f || {};
    const name = String(f.name || "")
      .replace(/[\\/:*?"<>|]/g, "_")
      .trim()
      .slice(0, 150);
    if (!name) throw new Error("File has no name.");
    const mime = String(f.mime || "application/octet-stream");
    if (!/^(application\/pdf|image\/)/.test(mime))
      throw new Error(
        name +
          ": share drawings as PDF or images (JPG / PNG) - clients open them on their phone.",
      );
    const b64 = String(f.data || "");
    if (b64.length * 0.75 > CT_FILE_MAX)
      throw new Error(name + " is too large (max 25 MB).");
    const r = jfSave(
      "Client Drawings/" + a.wo.replace(/[\\/:*?"<>|]/g, "_"),
      Utilities.newBlob(Utilities.base64Decode(b64), mime, name),
      s.u,
    );
    const out = locked_(() =>
      ctDrWrite_(a.wo, (L) => {
        if (L.length >= CT_FILES)
          throw new Error("Up to " + CT_FILES + " drawings per order.");
        const x = {
          id: r.id,
          name: r.name,
          size: r.size,
          mime: mime,
          title: txt_(f.title, 120) || name.replace(/\.[^.]+$/, ""),
          by: String(s.u),
          on: ctYmd_(new Date()),
          st: "Pending",
          cmt: "",
          rOn: "",
          seen: true,
        };
        L.push(x);
        return ctDrOut_(x);
      }),
    );
    if (ck) C.put(ck, JSON.stringify(out), 600);
    return out;
  });
}
function api_ctFileDel(t, wo, id, rid) {
  return timed_(rid, () => {
    needX_(t, "ctrack", "edit", "remove drawings");
    return locked_(() =>
      ctDrWrite_(String(wo), (L) => {
        const i = L.findIndex((x) => x.id === String(id));
        if (i < 0)
          throw new Error("Drawing not found - it may already be removed.");
        L.splice(i, 1);
        return { n: L.length };
      }),
    );
  });
}
function api_ctFileGet(t, wo, id) {
  access_(t, "ctrack");
  const s = ses_(t),
    m = ctManual_()[lc_(wo)];
  if (!m || !(m.dr || []).some((x) => x.id === String(id)))
    throw new Error("This drawing is not on order " + wo + ".");
  if (typeof jfGet !== "function")
    throw new Error("JaroiFiles.gs is not in this Apps Script project.");
  return jfGet(String(id), s.u);
}
/** The team opened the order: the client's new replies are now seen (menu count goes down). */
function api_ctSeen(t, wo) {
  access_(t, "ctrack");
  const m = ctManual_()[lc_(wo)];
  if (!m || !(m.dr || []).some((x) => x.seen === false)) return { n: 0 };
  return locked_(() =>
    ctDrWrite_(String(wo), (L) => {
      let n = 0;
      L.forEach((x) => {
        if (x.seen === false) {
          x.seen = true;
          n++;
        }
      });
      return { n: n };
    }),
  );
}
/** Menu count for the team: drawings the client has answered that nobody has looked at yet. */
function ctBadge_() {
  const M = ctManual_();
  let n = 0;
  Object.keys(M).forEach((k) =>
    (M[k].dr || []).forEach((x) => {
      if (x.seen === false) n++;
    }),
  );
  return n;
}
function api_ctBadge(t) {
  access_(t, "ctrack");
  return { n: ctBadge_() };
}

/** Accounts the login matches: Project No (or WO No) + one of the mobile numbers on file. */
function ctFind_(pno, mob) {
  const p = lc_(pno).replace(/\s+/g, ""),
    m = String(mob || "")
      .replace(/\D/g, "")
      .slice(-10);
  if (!p || m.length !== 10) return [];
  return accAll_().list.filter(
    (a) =>
      (lc_(a.wo).replace(/\s+/g, "") === p ||
        lc_(ctProj_(a)).replace(/\s+/g, "") === p) &&
      ctPhones_(a).indexOf(m) >= 0,
  );
}
/** Client logs in. Returns a key the phone keeps (stays valid while the mobile number on the account is the same). */
function api_clientLogin(pno, mob) {
  pno = String(pno || "")
    .trim()
    .slice(0, 40);
  mob = String(mob || "")
    .trim()
    .slice(0, 20);
  if (!pno) throw new Error("Enter your Project No.");
  if (String(mob).replace(/\D/g, "").length < 10)
    throw new Error("Enter your 10-digit mobile number.");
  const c = CacheService.getScriptCache(),
    fk = "ctf_" + lc_(pno).replace(/\W/g, "").slice(0, 40),
    fails = +c.get(fk) || 0;
  if (fails >= CT_TRIES)
    throw new Error("Too many tries. Please wait 15 minutes, or call us.");
  const L = ctFind_(pno, mob);
  if (!L.length) {
    c.put(fk, String(fails + 1), 900);
    throw new Error(
      "We could not find an order with this Project No and mobile number. Please check both, or call us.",
    );
  }
  c.remove(fk);
  const m = String(mob).replace(/\D/g, "").slice(-10),
    key = ["*", m].join("|"),
    d = ctClientData_(ctByMob_(m));
  d.sel = L[0].wo; // open the order they logged in with; their other orders are one tap away
  return { key: key + "|" + ctSign_(key), d: d };
}
/** Opening the page again (saved key): fresh data, no login. */
function api_clientData(key) {
  const p = String(key || "").split("|");
  if (p.length !== 3 || ctSign_(p[0] + "|" + p[1]) !== p[2])
    throw new Error("LOGIN: Please log in again.");
  const L =
    p[0] === "*"
      ? ctByMob_(p[1])
      : accAll_().list.filter(
          (a) =>
            p[0].split("~").map(lc_).indexOf(lc_(a.wo)) >= 0 &&
            ctPhones_(a).indexOf(p[1]) >= 0,
        );
  if (!L.length) throw new Error("LOGIN: Please log in again.");
  return ctClientData_(L);
}
/** Every order (account) with this mobile number - a client with several POs sees all of them, newest first. */
function ctByMob_(m) {
  return accAll_()
    .list.filter((a) => ctPhones_(a).indexOf(m) >= 0)
    .reverse();
}
/** The key the phone keeps -> the orders it may see. */
function ctKeyOrders_(key) {
  const p = String(key || "").split("|");
  if (p.length !== 3 || ctSign_(p[0] + "|" + p[1]) !== p[2])
    throw new Error("LOGIN: Please log in again.");
  return p[0] === "*"
    ? ctByMob_(p[1])
    : accAll_().list.filter(
        (a) =>
          p[0].split("~").map(lc_).indexOf(lc_(a.wo)) >= 0 &&
          ctPhones_(a).indexOf(p[1]) >= 0,
      );
}
/** Client opens a drawing of their own order. */
function api_clientFile(key, wo, id) {
  const a = ctKeyOrders_(key).find((x) => lc_(x.wo) === lc_(wo));
  if (!a) throw new Error("LOGIN: Please log in again.");
  const m = ctManual_()[lc_(a.wo)];
  if (!m || !(m.dr || []).some((x) => x.id === String(id)))
    throw new Error("This drawing is no longer shared. Please refresh.");
  if (typeof jfGet !== "function")
    throw new Error("Drawings are not available right now - please call us.");
  return jfGet(String(id), "Client " + a.wo);
}
/** Client approves a drawing, or asks for changes (with a comment). The team sees it in Client Tracking (red count). */
function api_clientReview(key, wo, id, ok, cmt) {
  const a = ctKeyOrders_(key).find((x) => lc_(x.wo) === lc_(wo));
  if (!a) throw new Error("LOGIN: Please log in again.");
  cmt = String(cmt || "")
    .replace(/\s+/g, " ")
    .trim()
    .slice(0, 600);
  if (!ok && !cmt) throw new Error("Please write what should be changed.");
  locked_(() =>
    ctDrWrite_(a.wo, (L) => {
      const x = L.find((y) => y.id === String(id));
      if (!x)
        throw new Error("This drawing is no longer shared. Please refresh.");
      x.st = ok ? "Approved" : "Changes requested";
      x.cmt = cmt;
      x.rOn = ctYmd_(new Date());
      x.seen = false;
    }),
  );
  return ctClientData_(ctKeyOrders_(key));
}
/** Payment history for the client: no K / P. Money booked in different parts on the same day (and corrections that move money
   between parts) is shown as ONE payment per day - so the client never sees how it was split. Newest first. */
function ctPays_(pays, mask) {
  const by = {},
    order = [];
  (pays || []).forEach((p) => {
    const v = nv_(p.amt);
    if (!v) return;
    const d = ctD_(p.dt) || String(p.dt || ""),
      k = d;
    if (!by[k]) {
      by[k] = { dt: d, amt: 0, modes: [], refs: [] };
      order.push(k);
    }
    const o = by[k];
    o.amt = r2_(o.amt + v);
    const m = String(p.mode || "").trim();
    if (m && !/^other$/i.test(m) && o.modes.indexOf(m) < 0) o.modes.push(m);
    const r = String(p.ref || "").trim();
    if (r && v > 0 && o.refs.indexOf(r) < 0) o.refs.push(r);
  });
  return order
    .map((k) => by[k])
    .filter((o) => o.amt > 0.5)
    .map((o) => ({
      dt: o.dt,
      amt: o.amt,
      mode: o.modes.join(" + ") || "Payment",
      ref: o.refs.length === 1 ? mask(o.refs[0]) : "",
    }))
    .reverse();
}
/** What the client sees - only their own order, nothing internal. Cached until accounts / payments / WOs / tracking change. */
function ctClientData_(L) {
  const stamp = (() => {
    try {
      const g = CacheService.getScriptCache().getAll([
        "g_accounts",
        "g_payments",
        "g_wos",
        "g_ctrack",
      ]);
      return ["accounts", "payments", "wos", "ctrack"]
        .map((k) => g["g_" + k] || "0")
        .join(".");
    } catch (e) {
      return String(Date.now());
    }
  })();
  const ck = "cp2_" + L.map((a) => lc_(a.wo)).join("~") + "_" + stamp;
  try {
    const hit = cget_(ck);
    if (hit) return hit;
  } catch (e) {
    /* ignore */
  }
  const mask = (v) => {
    v = String(v || "").trim();
    return v.length > 4 ? "••" + v.slice(-4) : v;
  };
  const out = {
    at: fmtDate_(new Date()),
    cfg: ctCfg_(),
    orders: L.map((a) => {
      const S = ctStages_(a),
        c = a.c;
      return {
        wo: a.wo,
        proj: ctProj_(a),
        client: a.client,
        site: /^project /i.test(a.site) ? "" : a.site,
        sales: a.sales,
        woDt: ctD_(a.woDt),
        status: S.status,
        tone: S.tone,
        msg: S.msg,
        upd: S.upd,
        stages: S.stages.map((x) => ({
          k: x.k,
          n: x.n,
          state: x.state,
          dt: x.dt,
          exp: x.exp,
          note: x.note,
        })),
        money: {
          total: c.total,
          paid: c.rcv,
          due: c.bal,
          dueNow: c.dueNow,
          pct: c.pct,
        },
        schedule: c.stages.map((x) => ({
          n: x.l,
          p: x.p,
          amt: x.pay,
          paid: x.got,
          pend: x.pend,
          state: x.state,
          on: x.on ? ctD_(x.on) : "",
        })),
        pays: ctPays_(a.pays, mask),
        products: (a.products || [])
          .map((p) => ({ n: String(p.n || ""), qty: String(p.qty || "") }))
          .filter((p) => p.n),
        drawings: ((ctManual_()[lc_(a.wo)] || {}).dr || [])
          .map(ctDrOut_)
          .map((x) => ({
            id: x.id,
            title: x.title,
            name: x.name,
            size: x.size,
            mime: x.mime,
            on: x.on,
            st: x.st,
            cmt: x.cmt,
            rOn: x.rOn,
          }))
          .reverse(),
      };
    }),
  };
  try {
    cput_(ck, out, 21600);
  } catch (e) {
    /* ignore */
  }
  return out;
}
