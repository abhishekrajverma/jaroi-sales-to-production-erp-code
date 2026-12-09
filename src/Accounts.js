/* =====================================================================
 * Accounts.gs - the ACCOUNTS module: client accounts, payments, dashboard, Excel import (one account per WO).
 * Kept in its own file: it only uses the shared helpers of Code.gs (login, sheet cache, locks); Code.gs only points
 * to it (sheet names in SH, list screens in VIEW_), so the two can be changed separately.
 * Same sums as the accounts team's Excel (one tab per project, e.g. J246):
 *   product values (Kitchen / Wardrobe / Vanity ...) + additional figure - discount = net product value
 *   net is split into billing parts (default K 50% with 0% tax, P 50% with 18% tax); project value = parts + their tax
 *   payment stages of the project value (default 40% advance, 30% after carcass dispatch, 20% after shutter dispatch,
 *   10% after installation); payments are logged per part (K / P) and fill the stages in order.
 * ===================================================================== */
const ACC_HEAD = [
  "WO No",
  "Client",
  "Site",
  "Phone#",
  "Sales person",
  "WO Dt",
  "Products",
  "Additional",
  "Discount",
  "Split",
  "Payment terms",
  "Milestones",
  "Product value",
  "Taxes",
  "Project value",
  "Notes",
  "Created by",
  "Created on",
  "Updated on",
  "On hold",
  "On hold since",
  "Written off",
  "Write-off note",
  "Written off on",
  "Work Order",
]; // WO No column = the Project No (J246, 2026-J250); Work Order = the production WO given when the BOM is published
const PAY_HEAD = [
  "Payment ID",
  "Payment Dt",
  "WO No",
  "Client",
  "Part",
  "Amount",
  "Mode",
  "Paid by",
  "Reference",
  "Remarks",
  "Entered by",
  "Entered on",
];
const ACC_SPLIT = [
  { l: "K", p: 50, tax: 0 },
  { l: "P", p: 50, tax: 18 },
];
const ACC_STAGES = [
  { l: "Advance", p: 40 },
  { l: "Carcass Dispatch", p: 30 },
  { l: "Shutter Dispatch", p: 20 },
  { l: "Installation Done", p: 10 },
];
/* Payment terms the accounts team picks from (Admin can change them in "Split & terms") */
const ACC_TERMS = [
  {
    id: "T1",
    name: "50% Adv - 50% Before Dispatch",
    stages: [
      { l: "Advance", p: 50 },
      { l: "Before Dispatch", p: 50 },
    ],
  },
  { id: "T2", name: "40-30-20-10", stages: ACC_STAGES },
];
function accTerms_() {
  return accJson_(
    PropertiesService.getScriptProperties().getProperty("ACC_TERMS"),
    ACC_TERMS,
  );
}
/** Which term an account's stages match ('' = custom stages). */
function accTermOf_(id, stages) {
  const T = accTerms_(),
    t = T.find((x) => lc_(x.id) === lc_(id));
  if (t) return t;
  return (
    T.find(
      (x) =>
        x.stages.length === stages.length &&
        x.stages.every(
          (y, i) =>
            lc_(y.l) === lc_(stages[i].l) && nv_(y.p) === nv_(stages[i].p),
        ),
    ) || null
  );
}
/** One spelling for every stage name: "after carcass dispatch" -> "After Carcass Dispatch". */
function accStageL_(l) {
  return String(l == null ? "" : l)
    .replace(/\s+/g, " ")
    .trim()
    .replace(/(^|[\s(\/-])([a-z])/g, (m, a, b) => a + b.toUpperCase());
}
/** Same stage written differently (case, spaces, "After ...", "... Done") -> one key, so the dashboard adds them together. */
function accStageK_(l) {
  return String(l == null ? "" : l)
    .toLowerCase()
    .replace(/[^a-z0-9%]+/g, " ")
    .trim()
    .replace(/^after /, "")
    .replace(/ done$/, "")
    .replace(/ /g, "");
}
const PAY_MODES = ["Bank transfer", "UPI", "Cheque", "Cash", "Card", "Other"];

function accSheet_(key) {
  const ss = SpreadsheetApp.getActive(),
    H = key === "accounts" ? ACC_HEAD : PAY_HEAD;
  let sh = ss.getSheetByName(SH[key].s);
  if (!sh) {
    sh = ss.insertSheet(SH[key].s);
    sh.getRange(1, 1, 1, H.length).setValues([
      H.map(() =>
        key === "accounts"
          ? "Client account (one row per WO) - made in the web app"
          : "Client payments - added in the web app",
      ),
    ]);
    sh.getRange(INV_CFG.headerRow, 1, 1, H.length)
      .setValues([H])
      .setFontWeight("bold");
    sh.setFrozenRows(INV_CFG.headerRow);
    HDR_ = {};
  }
  const have = hdrs_(sh),
    miss = H.filter((h) => have.indexOf(h) < 0);
  if (miss.length) {
    const c = have.filter(String).length + 1;
    if (sh.getMaxColumns() < c + miss.length - 1)
      sh.insertColumnsAfter(
        sh.getMaxColumns(),
        c + miss.length - 1 - sh.getMaxColumns(),
      );
    sh.getRange(INV_CFG.headerRow, c, 1, miss.length)
      .setValues([miss])
      .setFontWeight("bold");
    HDR_ = {};
  }
  return sh;
}
function accJson_(v, d) {
  try {
    const x = JSON.parse(String(v || ""));
    return x == null ? d : x;
  } catch (e) {
    return d;
  }
}
function accDefaults_() {
  const P = PropertiesService.getScriptProperties();
  const terms = accTerms_(),
    dt = P.getProperty("ACC_TERM") || "T2",
    d = terms.find((x) => x.id === dt) || terms[terms.length - 1];
  return {
    split: accJson_(P.getProperty("ACC_SPLIT"), ACC_SPLIT),
    stages: d ? d.stages : ACC_STAGES,
    terms: terms,
    term: d ? d.id : "",
    modes: PAY_MODES,
  };
}

/** The money core - the SAME code is in AccountsUI.html (live form), so screen, ledger and import always agree.
   a.products = [{n, qty, v, tax?, fix?, adj?:[{n, v}]}]: v = quoted value. fix = keeps its own value (no share of the additional
     figure / discount, like a typed-in cell in the Excel). adj = changes after the discount (measurement difference, cancelled
     item, round off ...).
   a.split = [{l, p, tax, amt?, incl?}]: a billing part (K / P). amt = fixed amount (e.g. P = Rs 24,00,000 billed, K = the rest);
     parts without amt share what is left by p %. incl = the tax is INSIDE that share (Julka: K 70%, P 30% incl. 18% GST - the
     project value stays the same, the GST is carved out of P). Without incl the tax is added on top. */
function accCore_(a) {
  const N = (v) => {
      const x = Number(String(v == null ? "" : v).replace(/,/g, ""));
      return isFinite(x) ? x : 0;
    },
    B = (v) => v == null || String(v).trim() === "";
  const prods = (a.products || []).map((x) => ({
    n: String(x.n == null ? "" : x.n),
    qty: x.qty == null ? "" : x.qty,
    v: N(x.v),
    tax: B(x.tax) ? "" : N(x.tax),
    fix: x.fix ? 1 : 0,
    adj: (Array.isArray(x.adj) ? x.adj : [])
      .map((y) => ({ n: String(y.n == null ? "" : y.n), v: N(y.v) }))
      .filter((y) => y.v),
  }));
  const base = prods.reduce((s, x) => s + (x.fix ? 0 : x.v), 0),
    add = N(a.add),
    disc = N(a.disc),
    gross = base + add,
    fac = gross ? 1 - disc / gross : 0;
  const pn = prods.map((x) => {
    const sh = x.fix ? x.v : (x.v + (base ? (x.v / base) * add : 0)) * fac,
      adj = x.adj.reduce((s, y) => s + y.v, 0);
    return { x: x, sh: sh, adj: adj, nv: sh + adj };
  });
  const net = pn.reduce((s, y) => s + y.nv, 0);
  const split = (
    a.split && a.split.length
      ? a.split
      : [
          { l: "K", p: 50, tax: 0 },
          { l: "P", p: 50, tax: 18 },
        ]
  ).map((x) => ({
    l: String(x.l == null ? "" : x.l),
    p: N(x.p),
    tax: N(x.tax),
    amt: B(x.amt) ? "" : N(x.amt),
    incl: x.incl ? 1 : 0,
  }));
  const fixed = split.reduce((s, x) => s + (x.amt === "" ? 0 : x.amt), 0),
    rest = net - fixed,
    plain = split.every((x) => x.amt === "" && !x.incl);
  const W = split.reduce((s, x) => s + x.p * x.tax, 0),
    own = plain && prods.some((x) => x.tax !== ""),
    eff0 = W / 10000;
  const taxAll = own
    ? pn.reduce((s, y) => s + y.nv * (y.x.tax === "" ? eff0 : y.x.tax / 100), 0)
    : 0;
  const parts = split.map((x) => {
    const sh = x.amt === "" ? (rest * x.p) / 100 : x.amt,
      r = x.tax / 100;
    let val = sh,
      tax = sh * r;
    if (own) tax = taxAll * (W ? (x.p * x.tax) / W : x.p / 100);
    else if (x.incl) {
      val = sh / (1 + r);
      tax = sh - val;
    }
    return {
      l: x.l,
      p: x.p,
      amt: x.amt,
      incl: x.incl,
      tax: x.tax,
      share: sh,
      val: val,
      taxAmt: tax,
      tot: val + tax,
    };
  });
  const total = parts.reduce((s, x) => s + x.tot, 0),
    taxes = parts.reduce((s, x) => s + x.taxAmt, 0),
    k = net ? total / net : 0;
  pn.forEach((y) => {
    y.tot = own
      ? y.nv * (1 + (y.x.tax === "" ? eff0 : y.x.tax / 100))
      : y.nv * k;
  });
  return {
    prods: prods,
    pn: pn,
    base: base,
    add: add,
    disc: disc,
    net: net,
    parts: parts,
    total: total,
    taxes: taxes,
    pv: total - taxes,
    own: own,
    plain: plain,
    eff: plain ? eff0 : net ? total / net - 1 : 0,
    fixed: fixed,
    rest: rest,
  };
}
/** All the sums of one account. a = {products, add, disc, split, stages:[{l,p,on}]} (see accCore_), pays = [{part, amt}] */
function accCalc_(a, pays) {
  const C = accCore_(a),
    stages = a.stages && a.stages.length ? a.stages : ACC_STAGES;
  const parts = C.parts.map((x) => ({
    l: x.l,
    p: x.p,
    amt: x.amt === "" ? "" : r2_(x.amt),
    incl: x.incl,
    tax: x.tax,
    val: r2_(x.val),
    taxAmt: r2_(x.taxAmt),
    tot: r2_(x.tot),
    rcv: 0,
  }));
  const total = r2_(parts.reduce((s, x) => s + x.tot, 0)),
    taxes = r2_(parts.reduce((s, x) => s + x.taxAmt, 0)),
    net = r2_(C.net);
  let other = 0;
  (pays || []).forEach((p) => {
    const x = parts.find((q) => lc_(q.l) === lc_(p.part));
    if (x) x.rcv += nv_(p.amt);
    else other += nv_(p.amt);
  });
  parts.forEach((x) => {
    x.rcv = r2_(x.rcv);
    x.bal = r2_(x.tot - x.rcv);
  });
  const rcv = r2_(parts.reduce((s, x) => s + x.rcv, 0) + other),
    bal = r2_(total - rcv);
  let left = rcv,
    dueNow = 0,
    next = null;
  const st = stages.map((x, i) => {
    const pay = r2_((total * nv_(x.p)) / 100),
      got = r2_(Math.max(0, Math.min(left, pay)));
    left = r2_(left - got);
    const pend = r2_(pay - got),
      reached = i === 0 || !blank_(x.on),
      state =
        pend <= 0.5
          ? "Paid"
          : reached
            ? got > 0
              ? "Part paid"
              : "Due"
            : "Upcoming";
    if (pend > 0.5 && reached) dueNow += pend;
    if (pend > 0.5 && !next)
      next = { l: String(x.l), pend: pend, reached: reached };
    return {
      l: String(x.l),
      p: nv_(x.p),
      on: x.on ? String(x.on) : "",
      pay: pay,
      got: got,
      pend: pend,
      state: state,
    };
  });
  /* product-wise (like rows 4-9 of the sheet): each product's share of the project value and of the money received */
  const pr = C.pn.map((y) => {
    const x = y.x,
      tot = r2_(y.tot),
      got = total ? r2_((rcv * tot) / total) : 0;
    return {
      n: x.n,
      qty: x.qty,
      v: x.v,
      tax: x.tax,
      fix: x.fix,
      adj: x.adj,
      adjT: r2_(y.adj),
      rate: y.nv ? Math.round((y.tot / y.nv - 1) * 10000) / 100 : 0,
      net: r2_(y.nv),
      tot: tot,
      got: got,
      bal: r2_(tot - got),
    };
  });
  const status = !total
    ? "No value"
    : bal <= 0.5
      ? "Fully paid"
      : dueNow > 0.5
        ? "Payment due"
        : "Up to date";
  return {
    base: r2_(C.base),
    add: C.add,
    disc: C.disc,
    net: net,
    pv: r2_(total - taxes),
    taxes: taxes,
    total: total,
    rcv: rcv,
    bal: bal,
    pct: total ? Math.round((rcv / total) * 1000) / 10 : 0,
    dueNow: r2_(dueNow),
    next: next,
    parts: parts,
    stages: st,
    products: pr,
    own: C.own,
    plain: C.plain,
    eff: Math.round(C.eff * 10000) / 100,
    other: r2_(other),
    status: status,
  };
}
/** Pending of each stage split by billing part (K / P): each part's own payments fill that part's share of the stages in
 *  order; the stage's pending (after any write-off) is then shared out in that proportion, so K + P = the stage's pending. */
function accStageKP_(c) {
  const parts = c.parts || [],
    tot = c.total || 0;
  if (!parts.length || !c.stages) return;
  const raw = parts.map((x) => {
    let left = r2_((x.rcv || 0) + (tot ? ((c.other || 0) * x.tot) / tot : 0));
    return c.stages.map((st) => {
      const pay = r2_((x.tot * nv_(st.p)) / 100),
        got = Math.max(0, Math.min(left, pay));
      left = r2_(left - got);
      return r2_(pay - got);
    });
  });
  c.kpl = parts.map((x) => x.l);
  c.stages.forEach((st, i) => {
    const R0 = raw.reduce((a, r) => a + r[i], 0),
      pend = Math.max(0, st.pend || 0);
    const kp = parts.map((x, j) =>
      R0 > 0.005
        ? r2_((pend * raw[j][i]) / R0)
        : tot
          ? r2_((pend * x.tot) / tot)
          : 0,
    );
    const diff = r2_(pend - kp.reduce((a, v) => a + v, 0));
    if (kp.length && Math.abs(diff) >= 0.01) {
      const j = kp.indexOf(Math.max.apply(null, kp));
      kp[j] = r2_(kp[j] + diff);
    }
    st.kp = kp;
  });
}
/** "K 70% / P 30% incl. 18% GST" - how an account bills, in words. */
function accSplitTxt_(parts) {
  return parts
    .map(
      (p) =>
        p.l +
        " " +
        (p.amt !== "" && p.amt != null
          ? "Rs " + Math.round(p.amt).toLocaleString("en-IN")
          : p.p + "%") +
        (p.tax ? (p.incl ? " incl. " : " +") + p.tax + "% tax" : ""),
    )
    .join(" / ");
}
/** Every account with its sums, read once per request. */
function accAll_() {
  if (MEMO_.acc) return MEMO_.acc;
  const A = raw_("accounts"),
    a = ix_(A),
    P = raw_("payments"),
    p = ix_(P),
    byWo = {};
  P.d.forEach((r) => {
    const w = lc_(p(r, "WO No"));
    if (!w) return;
    (byWo[w] = byWo[w] || []).push({
      id: String(p(r, "Payment ID")),
      dt: String(p(r, "Payment Dt")),
      part: String(p(r, "Part")),
      amt: nv_(p(r, "Amount")),
      mode: String(p(r, "Mode")),
      who: String(p(r, "Paid by")),
      ref: String(p(r, "Reference")),
      rem: String(p(r, "Remarks")),
      by: String(p(r, "Entered by")),
      row: r[0],
    });
  });
  const list = A.d.map((r) => {
    const o = {
      row: r[0],
      wo: String(a(r, "WO No")).trim(),
      client: String(a(r, "Client")),
      site: String(a(r, "Site")),
      phone: String(a(r, "Phone#")),
      sales: String(a(r, "Sales person")),
      woDt: String(a(r, "WO Dt")),
      notes: String(a(r, "Notes")),
      products: accJson_(a(r, "Products"), []),
      add: nv_(a(r, "Additional")),
      disc: nv_(a(r, "Discount")),
      split: accJson_(a(r, "Split"), ACC_SPLIT),
      stages: accJson_(a(r, "Milestones"), ACC_STAGES).map((x) =>
        Object.assign({}, x, { l: accStageL_(x.l) }),
      ),
      term: String(a(r, "Payment terms") || "").trim(),
    };
    {
      const tm = accTermOf_(o.term, o.stages);
      o.term = tm ? tm.id : "";
      o.termName = tm ? tm.name : "Custom stages";
    }
    o.pays = (byWo[lc_(o.wo)] || []).sort(
      (x, y) => (dk_(x.dt) || 0) - (dk_(y.dt) || 0),
    );
    o.c = accCalc_(o, o.pays);
    o.hold = String(a(r, "On hold") || "").trim();
    o.holdOn = String(a(r, "On hold since") || "").trim();
    if (o.hold) {
      /* token only / not confirmed: kept, but left out of due now, outstanding and the dashboard totals */
      o.c.hold = 1;
      o.c.status = "On hold";
      o.c.dueNow = 0;
      o.c.next = null;
      o.c.stages.forEach((x) => {
        if (
          x.state === "Due" ||
          x.state === "Part paid" ||
          x.state === "Upcoming"
        )
          x.state = "On hold";
      });
    }
    o.wono = String(a(r, "Work Order") || "").trim();
    o.woff = nv_(a(r, "Written off"));
    o.woffNote = String(a(r, "Write-off note") || "").trim();
    o.woffOn = String(a(r, "Written off on") || "").trim();
    if (o.woff > 0.5 && !o.hold) accWoff_(o.c, o.woff);
    accStageKP_(o.c);
    const lp = o.pays[o.pays.length - 1];
    o.last = lp ? lp.dt : "";
    return o;
  });
  return (MEMO_.acc = { list: list, byWo: byWo });
}
const inrTxt_ = (n) => "Rs. " + Math.round(n).toLocaleString("en-IN");
/* ---------- Write off (bad debt): money accounts know will never come ----------
 * The account and its payments stay. The written-off amount is taken off the balance - from the LAST stages backwards
 * (those are the ones that will never be paid), and from each billing part in proportion to what it still owes - so
 * Balance, Due now, Outstanding, ageing and every dashboard total leave it out. The dashboard shows the written-off total apart. */
function accWoff_(c, amt) {
  const eff = r2_(Math.min(amt, Math.max(0, c.bal)));
  if (!(eff > 0.5)) return;
  c.woff = eff;
  c.balGross = c.bal;
  let left = eff;
  for (let i = c.stages.length - 1; i >= 0 && left > 0.005; i--) {
    const x = c.stages[i],
      cut = r2_(Math.min(left, Math.max(0, x.pend)));
    if (!(cut > 0)) continue;
    x.pend = r2_(x.pend - cut);
    x.woff = cut;
    left = r2_(left - cut);
    if (x.pend <= 0.5) x.state = "Written off";
  }
  const pos = c.parts.reduce((a, p) => a + Math.max(0, p.bal), 0);
  c.parts.forEach((p) => {
    const cut = pos > 0 ? r2_((eff * Math.max(0, p.bal)) / pos) : 0;
    p.woff = cut;
    p.bal = r2_(p.bal - cut);
  });
  c.bal = r2_(c.bal - eff);
  let due = 0,
    next = null;
  c.stages.forEach((x, i) => {
    const reached = i === 0 || !blank_(x.on);
    if (x.pend > 0.5 && reached) due += x.pend;
    if (x.pend > 0.5 && !next)
      next = { l: x.l, pend: x.pend, reached: reached };
  });
  c.dueNow = r2_(due);
  c.next = next;
  c.status =
    c.bal <= 0.5
      ? "Written off"
      : c.dueNow > 0.5
        ? "Payment due"
        : "Up to date";
}
/** Accounts: write off what a client will never pay (amt 0 = take the write-off back). */
function api_accWriteOff(t, wo, amt, note, rid) {
  return timed_(rid, () => {
    access_(t, "accounts");
    const s = ses_(t);
    if (!canEdit_(s, "accounts"))
      throw new Error(
        "You do not have permission to change client accounts. Ask the Admin to tick it in Users.",
      );
    amt = r2_(nv_(amt));
    note = txt_(note, 200).trim();
    if (amt < 0) throw new Error("The amount cannot be negative.");
    if (amt > 0 && !note)
      throw new Error(
        "Write why this money will not come (e.g. Client refused to pay the balance).",
      );
    const o = accAll_().list.find((x) => lc_(x.wo) === lc_(wo));
    if (!o) throw new Error("Account " + wo + " not found.");
    if (o.hold) throw new Error(o.wo + " is on hold - make it active first.");
    const gross = r2_(o.c.balGross != null ? o.c.balGross : o.c.bal);
    if (amt > gross + 0.5)
      throw new Error(
        "Only " +
          inrTxt_(gross) +
          " is pending on " +
          o.wo +
          " - you cannot write off more than that.",
      );
    return locked_(function () {
      const sh = accSheet_("accounts");
      ensureCols_(sh, ["Written off", "Write-off note", "Written off on"]);
      const h = hdrs_(sh),
        f = INV_CFG.firstDataRow,
        n = sh.getLastRow() - f + 1,
        wc = h.indexOf("WO No") + 1;
      const v = n > 0 ? sh.getRange(f, wc, n, 1).getDisplayValues() : [],
        k = v.findIndex((x) => lc_(x[0]) === lc_(wo));
      if (k < 0) throw new Error("Account " + wo + " not found.");
      const row = f + k,
        set = (name, val) =>
          sh.getRange(row, h.indexOf(name) + 1).setValue(val);
      set("Written off", amt > 0 ? amt : "");
      set("Write-off note", amt > 0 ? note : "");
      set("Written off on", amt > 0 ? new Date() : "");
      const nc = h.indexOf("Notes") + 1;
      if (nc) {
        const old = String(sh.getRange(row, nc).getValue() || ""),
          line =
            fmtDate_(new Date()) +
            ": " +
            (amt > 0
              ? "written off " + inrTxt_(amt) + " - " + note
              : "write-off taken back") +
            " (" +
            s.u +
            ")";
        sh.getRange(row, nc).setValue((old ? old + "\n" : "") + line);
      }
      touch_("accounts", row);
      bust_(["accounts"]);
      return { wo: o.wo, amt: amt };
    });
  });
}

/* list screens */
function accView_() {
  const L = accAll_().list,
    m = {};
  L.forEach((o) => (m[o.row] = o));
  const V = shape_(
    plus_(raw_("accounts"), [
      "Received",
      "Balance",
      "% received",
      "Due now",
      "Next stage",
      "Last payment",
      "Payment status",
    ]),
    null,
    (x) => {
      const o = m[x.row];
      if (!o) return;
      const c = o.c;
      x.s("Product value", c.net);
      x.s("Taxes", c.taxes);
      x.s("Project value", c.total);
      x.s("Received", c.rcv);
      x.s("Balance", c.bal);
      x.s("% received", c.pct + "%");
      x.s("Due now", c.dueNow);
      x.s(
        "Next stage",
        o.hold
          ? "On hold: " + o.hold
          : c.woff && c.bal <= 0.5
            ? "Written off " + inrTxt_(c.woff) + " - " + o.woffNote
            : c.next
              ? c.next.l + " - " + inrTxt_(c.next.pend)
              : "",
      );
      x.s("Last payment", o.last);
      x.s("Payment status", c.status);
      x.s(
        "Products",
        o.products
          .map((p) => p.n + (blank_(p.qty) ? "" : " x" + p.qty))
          .join(", "),
      );
      x.s(
        "Payment terms",
        o.term ? o.term + " - " + o.termName : "Custom stages",
      );
      x.s("Split", accSplitTxt_(o.c.parts));
    },
  );
  const out = moveFront_(V, [
    "WO No",
    "Client",
    "Project value",
    "Received",
    "% received",
    "Balance",
    "Due now",
    "Payment status",
    "Payment terms",
    "Next stage",
    "Last payment",
    "Products",
    "Site",
  ]);
  out.hide = [
    "Milestones",
    "Created on",
    "Updated on",
    "Notes",
    "Product value",
    "Taxes",
    "On hold",
    "On hold since",
    "Written off",
    "Write-off note",
    "Written off on",
  ];
  return out;
}
function payView_() {
  const acc = {};
  accAll_().list.forEach((o) => (acc[lc_(o.wo)] = o));
  return shape_(plus_(raw_("payments"), ["Check"]), null, (x) => {
    setId_("payments", x);
    const o = acc[lc_(x.g("WO No"))];
    if (o && blank_(x.g("Client"))) x.s("Client", o.client);
    x.s(
      "Check",
      !o
        ? "WO not in Client Accounts"
        : !o.c.parts.some((p) => lc_(p.l) === lc_(x.g("Part")))
          ? "Part not in this account"
          : nv_(x.g("Amount")) === 0
            ? "Amount missing"
            : "OK",
    );
  });
}

/* ---- create / edit an account ---- */
function api_accDefaults(t) {
  access_(t, "accounts");
  const d = accDefaults_();
  d.wos = accWoList_();
  try {
    d.products = (woLink_().products || []).slice(0, 500);
  } catch (e) {
    d.products = [];
  } // Production product list (same as New Work Order)
  return d;
}
/** Work orders not yet in Client Accounts, for the "pick a WO" list. */
function accWoList_() {
  const A = raw_("accounts"),
    ga = ix_(A),
    have = {};
  A.d.forEach((r) => (have[lc_(ga(r, "WO No"))] = 1));
  let W;
  try {
    W = raw_("wos");
  } catch (e) {
    return [];
  }
  const w = ix_(W),
    seen = {},
    out = [];
  W.d.forEach((r) => {
    const wo = String(w(r, "WO No")).trim();
    if (
      !wo ||
      have[lc_(wo)] ||
      seen[lc_(wo)] ||
      /pending/i.test(String(w(r, "WO No status")))
    )
      return;
    seen[lc_(wo)] = 1;
    out.push({ wo: wo, client: String(w(r, "Client")) });
  });
  return out.slice(-300).reverse();
}
/** Values from Work Orders to start a new account (client, products with their net amounts, discount ...). */
function api_accPrefill(t, wo) {
  access_(t, "accounts");
  wo = String(wo || "").trim();
  if (!wo) return null;
  let W;
  try {
    W = raw_("wos");
  } catch (e) {
    return null;
  }
  const w = ix_(W),
    rows = W.d.filter((r) => lc_(w(r, "WO No")) === lc_(wo));
  if (!rows.length) return null;
  const r0 = rows[0],
    g = (n) => String(w(r0, n) || "").trim();
  return {
    wo: g("WO No"),
    client: g("Client"),
    phone: g("Phone#"),
    sales: g("Sales person"),
    woDt: g("WO Dt"),
    site: g("Project No") ? "Project " + g("Project No") : "",
    products: rows.map((r) => ({
      n: String(w(r, "Product")),
      qty: String(w(r, "Qty")),
      v: nv_(w(r, "Net amount")) || nv_(w(r, "Amount")),
    })),
    add: nv_(g("Misc charges")),
    disc: nv_(g("Special discount")),
  };
}
function accClean_(o) {
  const N = (v, lab) =>
    blank_(v) ? 0 : num_(String(v).replace(/,/g, ""), lab);
  const products = (Array.isArray(o.products) ? o.products : [])
    .map((x, i) => {
      const adj = (Array.isArray(x.adj) ? x.adj : [])
        .slice(0, 20)
        .map((y, j) => ({
          n: txt_(y.n, 80).trim(),
          v: N(y.v, "Product " + (i + 1) + " change " + (j + 1)),
        }))
        .filter((y) => y.v);
      const p = {
        n: txt_(x.n, 80).trim(),
        qty: txt_(x.qty, 20),
        v: N(x.v, "Product " + (i + 1) + " value"),
        tax: blank_(x.tax) ? "" : N(x.tax, "Product " + (i + 1) + " tax %"),
      };
      if (x.fix) p.fix = 1;
      if (adj.length) p.adj = adj;
      return p;
    })
    .filter((x) => x.n || x.v || x.adj);
  if (!products.length)
    throw new Error("Add at least one product with its value.");
  products.forEach((x, i) => {
    if (!x.n) throw new Error("Product " + (i + 1) + ": name is required.");
    if (x.tax !== "" && (x.tax < 0 || x.tax > 100))
      throw new Error(x.n + ": tax % must be between 0 and 100.");
  });
  const split = (Array.isArray(o.split) && o.split.length ? o.split : ACC_SPLIT)
    .map((x, i) => {
      const q = {
        l: txt_(x.l, 12).trim().toUpperCase(),
        p: N(x.p, "Split " + (i + 1) + " %"),
        tax: N(x.tax, "Split " + (i + 1) + " tax %"),
      };
      if (!blank_(x.amt))
        q.amt = N(x.amt, "Split " + (i + 1) + " fixed amount");
      if (x.incl) q.incl = 1;
      return q;
    })
    .filter((x) => x.l || x.p || x.amt != null);
  if (!split.length || split.length > 6)
    throw new Error("Use 1 to 6 billing parts (e.g. K and P).");
  const sl = {};
  split.forEach((x) => {
    if (!x.l)
      throw new Error("Every billing part needs a short name (e.g. K, P).");
    if (sl[x.l]) throw new Error("Billing part " + x.l + " is used twice.");
    sl[x.l] = 1;
    if (x.amt != null) {
      x.p = 0;
      if (x.amt < 0)
        throw new Error(
          "Billing part " + x.l + ": fixed amount cannot be minus.",
        );
    }
    if (x.p < 0 || x.tax < 0 || x.tax > 100)
      throw new Error(
        "Billing part " + x.l + ": % values must be between 0 and 100.",
      );
  });
  const pct = split.filter((x) => x.amt == null);
  if (!pct.length)
    throw new Error(
      "Keep one billing part without a fixed amount - it takes the rest (e.g. K = rest).",
    );
  if (Math.abs(pct.reduce((s, x) => s + x.p, 0) - 100) > 0.01)
    throw new Error(
      (pct.length < split.length
        ? "Parts without a fixed amount share the rest - their % must add up to 100"
        : "Billing parts must add up to 100%") +
        " (now " +
        r2_(pct.reduce((s, x) => s + x.p, 0)) +
        "%).",
    );
  const stages = (
    Array.isArray(o.stages) && o.stages.length ? o.stages : ACC_STAGES
  )
    .map((x, i) => ({
      l: accStageL_(txt_(x.l, 60)),
      p: N(x.p, "Stage " + (i + 1) + " %"),
      on: x.on ? fmtDate_(date_(x.on)) : "",
    }))
    .filter((x) => x.l || x.p);
  if (!stages.length) throw new Error("Add at least one payment stage.");
  stages.forEach((x, i) => {
    if (!x.l) throw new Error("Stage " + (i + 1) + " needs a name.");
    if (x.p <= 0) throw new Error(x.l + ": % must be more than 0.");
  });
  if (Math.abs(stages.reduce((s, x) => s + x.p, 0) - 100) > 0.01)
    throw new Error(
      "Payment stages must add up to 100% (now " +
        stages.reduce((s, x) => s + x.p, 0) +
        "%).",
    );
  const add = N(o.add, "Additional figure"),
    disc = N(o.disc, "Discount");
  if (disc < 0 || add < 0)
    throw new Error("Additional figure and discount cannot be negative.");
  const base = products.reduce((s, x) => s + (x.fix ? 0 : x.v), 0);
  if (disc && disc > base + add)
    throw new Error("Discount is more than the product value.");
  const C = accCore_({
    products: products,
    add: add,
    disc: disc,
    split: split,
  });
  if (!(C.net > 0))
    throw new Error(
      "Product value must be more than 0 (now " + inrTxt_(C.net) + ").",
    );
  if (C.rest < -0.5)
    throw new Error(
      "Fixed amounts (" +
        inrTxt_(C.fixed) +
        ") are more than the product value (" +
        inrTxt_(C.net) +
        ").",
    );
  return {
    products: products,
    split: split,
    stages: stages,
    add: add,
    disc: disc,
  };
}
/** Payment terms (T1 / T2 ... or custom stages) + all the checks of an account. */
function accPrep_(o) {
  const T = accTerms_(),
    term = String(o.term || "").trim(),
    tm = term ? T.find((x) => lc_(x.id) === lc_(term)) : null;
  if (term && !tm)
    throw new Error(
      "Payment terms " +
        term +
        " not found - choose " +
        T.map((x) => x.id).join(" / ") +
        ".",
    );
  if (!term && !o.stages)
    throw new Error(
      "Choose the payment terms (" +
        T.map((x) => x.id + " - " + x.name).join(", ") +
        ").",
    );
  if (tm) {
    const on = {};
    (o.stages || []).forEach((x) => {
      if (x && x.on) on[lc_(x.l)] = x.on;
    });
    o.stages = tm.stages.map((x) => ({
      l: x.l,
      p: x.p,
      on: on[lc_(x.l)] || "",
    }));
  }
  return { c: accClean_(o), tm: tm };
}
function api_accSave_x_(t, o) {
  access_(t, "accounts");
  const s = ses_(t);
  o = o || {};
  needNE_(t, "accounts", !!String(o.was || "").trim());
  const wo = txt_(o.wo, 40).trim(),
    client = txt_(o.client, 120).trim();
  if (!wo) throw new Error("WO No is required.");
  if (!client) throw new Error("Client name is required.");
  const P = accPrep_(o),
    c = P.c,
    tm = P.tm,
    woDt = o.woDt ? date_(o.woDt) : null;
  return locked_(function () {
    const sh = accSheet_("accounts"),
      h = hdrs_(sh),
      f = INV_CFG.firstDataRow,
      col = (n) => h.indexOf(n),
      n = sh.getLastRow() - f + 1;
    const ids =
      n > 0
        ? sh
            .getRange(f, col("WO No") + 1, n, 1)
            .getDisplayValues()
            .map((x) => String(x[0]).trim().toLowerCase())
        : [];
    const was = String(o.was || "").trim(),
      at = ids.indexOf(lc_(was || wo));
    if (was && at < 0) throw new Error("Account " + was + " no longer exists.");
    if (!was && at >= 0)
      throw new Error(
        "WO " + wo + " already has an account - open it from the list.",
      );
    if (was && lc_(was) !== lc_(wo) && ids.indexOf(lc_(wo)) >= 0)
      throw new Error("WO " + wo + " already has an account.");
    const row = at >= 0 ? f + at : nextEmptyRow_(sh, "WO No");
    if (row > sh.getMaxRows()) sh.insertRowsAfter(sh.getMaxRows(), 50);
    const old =
        at >= 0 ? sh.getRange(row, 1, 1, h.length).getValues()[0] : null,
      out = h.map((x, i) => (old ? old[i] : "")),
      put = (k, v) => {
        const i = col(k);
        if (i >= 0) out[i] = v;
      };
    const M = accCalc_(c, []);
    put("WO No", wo);
    put("Client", client);
    put("Site", txt_(o.site, 300));
    put("Phone#", txt_(o.phone, 40));
    put("Sales person", txt_(o.sales, 60));
    put("WO Dt", woDt || "");
    put("Products", JSON.stringify(c.products));
    put("Additional", c.add);
    put("Discount", c.disc);
    put("Split", JSON.stringify(c.split));
    put("Payment terms", tm ? tm.id : "Custom");
    put("Milestones", JSON.stringify(c.stages));
    put("Product value", M.net);
    put("Taxes", M.taxes);
    put("Project value", M.total);
    put("Notes", txt_(o.notes, 1000));
    if (!old) {
      put("Created by", s.u);
      put("Created on", new Date());
    } else put("Updated on", new Date());
    sh.getRange(row, col("WO No") + 1).setNumberFormat("@");
    sh.getRange(row, 1, 1, h.length).setValues([out]);
    if (was && lc_(was) !== lc_(wo)) {
      // WO No corrected: move its payments with it
      const ps = accSheet_("payments"),
        ph = hdrs_(ps),
        pw = ph.indexOf("WO No") + 1,
        pn = ps.getLastRow() - f + 1;
      if (pw && pn > 0) {
        const rg = ps.getRange(f, pw, pn, 1),
          v = rg.getDisplayValues();
        let ch = 0;
        v.forEach((x) => {
          if (lc_(x[0]) === lc_(was)) {
            x[0] = wo;
            ch++;
          }
        });
        if (ch) rg.setValues(v);
      }
    }
    bust_(["accounts", "payments"]);
    return { wo: wo, created: !old, total: M.total };
  });
}
function api_accSave(t, o, rid) {
  return timed_(rid, () => api_accSave_x_(t, o));
}
/** Mark a payment stage as reached (e.g. carcass dispatched on 20-Nov) - from then on its amount counts as due. */
function api_accStage(t, wo, i, on, rid) {
  return timed_(rid, () => {
    access_(t, "accounts");
    return locked_(function () {
      const sh = accSheet_("accounts"),
        h = hdrs_(sh),
        f = INV_CFG.firstDataRow,
        n = sh.getLastRow() - f + 1,
        wc = h.indexOf("WO No") + 1,
        mc = h.indexOf("Milestones") + 1;
      const v = n > 0 ? sh.getRange(f, wc, n, 1).getDisplayValues() : [],
        k = v.findIndex((x) => lc_(x[0]) === lc_(wo));
      if (k < 0) throw new Error("Account " + wo + " not found.");
      const cell = sh.getRange(f + k, mc),
        st = accJson_(
          cell.getValue(),
          ACC_STAGES.map((x) => Object.assign({}, x)),
        );
      if (!st[i]) throw new Error("Stage not found.");
      st[i].on = on ? fmtDate_(date_(on)) : "";
      cell.setValue(JSON.stringify(st));
      bust_(["accounts"]);
      return { ok: 1, on: st[i].on };
    });
  });
}
/** Put an account on hold (token received, client has not confirmed) or make it active again. On hold = the account and its
   payments stay, but it is left out of Due now, Outstanding and every dashboard total; the dashboard shows it apart. */
function api_accHold(t, wo, on, reason, rid) {
  return timed_(rid, () => {
    access_(t, "accounts");
    const s = ses_(t);
    reason = txt_(reason, 200).trim();
    if (on && !reason)
      throw new Error(
        "Write why it is on hold (e.g. Token only - no confirmation).",
      );
    return locked_(function () {
      const sh = accSheet_("accounts"),
        h = hdrs_(sh),
        f = INV_CFG.firstDataRow,
        n = sh.getLastRow() - f + 1,
        wc = h.indexOf("WO No") + 1;
      const v = n > 0 ? sh.getRange(f, wc, n, 1).getDisplayValues() : [],
        k = v.findIndex((x) => lc_(x[0]) === lc_(wo));
      if (k < 0) throw new Error("Account " + wo + " not found.");
      const hc = h.indexOf("On hold") + 1,
        dc = h.indexOf("On hold since") + 1,
        nc = h.indexOf("Notes") + 1,
        row = f + k;
      sh.getRange(row, hc).setValue(on ? reason : "");
      sh.getRange(row, dc).setValue(on ? new Date() : "");
      if (nc) {
        const old = String(sh.getRange(row, nc).getValue() || ""),
          line =
            fmtDate_(new Date()) +
            ": " +
            (on ? "put on hold - " + reason : "made active again") +
            " (" +
            s.u +
            ")";
        sh.getRange(row, nc).setValue((old ? old + "\n" : "") + line);
      }
      bust_(["accounts"]);
      return { wo: String(v[k][0]).trim(), on: !!on };
    });
  });
}
/** Admin: default billing parts and stages for new accounts. */
function api_accRules(t, split, terms, def) {
  const s = ses_(t);
  if (s.m.indexOf("Admin") < 0)
    throw new Error(
      "Only an Admin can change the default split and payment terms.",
    );
  const c = accClean_({
      products: [{ n: "x", v: 1 }],
      split: split,
      stages: ACC_STAGES,
    }),
    P = PropertiesService.getScriptProperties(),
    seen = {};
  const T = (Array.isArray(terms) ? terms : []).map((x, i) => {
    const id = txt_(x.id, 10).trim().toUpperCase(),
      name = txt_(x.name, 80).trim();
    if (!id)
      throw new Error("Payment term " + (i + 1) + " needs an ID (e.g. T3).");
    if (seen[id]) throw new Error("Payment term " + id + " is used twice.");
    seen[id] = 1;
    if (!name) throw new Error(id + ": write a name (e.g. 40-30-20-10).");
    let st;
    try {
      st = accClean_({
        products: [{ n: "x", v: 1 }],
        split: ACC_SPLIT,
        stages: x.stages,
      }).stages;
    } catch (e) {
      throw new Error(id + ": " + e.message);
    }
    return { id: id, name: name, stages: st.map((y) => ({ l: y.l, p: y.p })) };
  });
  if (!T.length) throw new Error("Keep at least one payment term.");
  P.setProperty("ACC_SPLIT", JSON.stringify(c.split));
  P.setProperty("ACC_TERMS", JSON.stringify(T));
  P.setProperty("ACC_TERM", T.some((x) => x.id === def) ? def : T[0].id);
  return accDefaults_();
}
/** One account with every sum and its payments - for the ledger window and the statement PDF. */
function api_accGet(t, wo) {
  access_(t, "accounts");
  const o = accAll_().list.find((x) => lc_(x.wo) === lc_(wo));
  if (!o) throw new Error("Account " + wo + " not found.");
  const s = ses_(t);
  return Object.assign({}, o, {
    canPay: can_(s, "payments"),
    canEditPay: canX_(s, "payments", "edit"),
  });
}

/* ---- payments ---- */
function api_paySave_x_(t, o) {
  access_(t, "payments");
  const s = ses_(t);
  o = o || {};
  const id = String(o.id || "").trim();
  needNE_(t, "payments", !!id);
  const wo = String(o.wo || "").trim(),
    acc = accAll_().list.find((x) => lc_(x.wo) === lc_(wo));
  if (!acc)
    throw new Error(
      "Choose the WO / client account first (Accounts > Client Accounts).",
    );
  const part = acc.c.parts.find((p) => lc_(p.l) === lc_(o.part));
  if (!part)
    throw new Error(
      "Choose " +
        acc.c.parts.map((p) => p.l).join(" or ") +
        " for this payment.",
    );
  const dt = date_(o.dt);
  if (!dt) throw new Error("Payment date is required.");
  if (dk_(dt) > todayKey_())
    throw new Error("Payment date cannot be in the future.");
  const amt = num_(
    String(o.amt == null ? "" : o.amt).replace(/,/g, ""),
    "Amount",
  );
  if (!amt) throw new Error("Amount is required.");
  const mode =
    PAY_MODES.indexOf(String(o.mode || "")) >= 0 ? String(o.mode) : "";
  if (!mode)
    throw new Error("Choose how it was paid (" + PAY_MODES.join(", ") + ").");
  if (amt < 0 && blank_(o.rem))
    throw new Error("A minus amount (refund / correction) needs a remark.");
  const prev = id ? (acc.pays.find((p) => p.id === id) || { amt: 0 }).amt : 0,
    newBal = r2_(acc.c.bal + prev - amt);
  if (newBal < -1 && !o.over)
    return {
      confirm:
        "This is " +
        inrTxt_(-newBal) +
        " more than the balance of " +
        acc.client +
        " (WO " +
        acc.wo +
        "). Save it anyway?",
    };
  return locked_(function () {
    const sh = accSheet_("payments"),
      h = hdrs_(sh),
      f = INV_CFG.firstDataRow,
      col = (n) => h.indexOf(n);
    let row = 0,
      old = null,
      pid = id;
    if (id) {
      const n = sh.getLastRow() - f + 1,
        v =
          n > 0
            ? sh.getRange(f, col("Payment ID") + 1, n, 1).getDisplayValues()
            : [];
      const k = v.findIndex((x) => String(x[0]).trim() === id);
      if (k < 0) throw new Error("Payment " + id + " no longer exists.");
      row = f + k;
      old = sh.getRange(row, 1, 1, h.length).getValues()[0];
    } else {
      pid = nextIds_("payments", 1)[0];
      row = nextEmptyRow_(sh, "Payment ID");
      if (row > sh.getMaxRows()) sh.insertRowsAfter(sh.getMaxRows(), 50);
    }
    const out = h.map((x, i) => (old ? old[i] : "")),
      put = (k, v) => {
        const i = col(k);
        if (i >= 0) out[i] = v;
      };
    put("Payment ID", pid);
    put("Payment Dt", dt);
    put("WO No", acc.wo);
    put("Client", acc.client);
    put("Part", part.l);
    put("Amount", amt);
    put("Mode", mode);
    put("Paid by", txt_(o.who, 80));
    put("Reference", txt_(o.ref, 80));
    put("Remarks", txt_(o.rem, 300));
    if (!old) {
      put("Entered by", s.u);
      put("Entered on", new Date());
    }
    sh.getRange(row, col("WO No") + 1).setNumberFormat("@");
    sh.getRange(row, 1, 1, h.length).setValues([out]);
    bust_(["payments", "accounts"]);
    return {
      id: pid,
      wo: acc.wo,
      client: acc.client,
      amt: amt,
      bal: newBal,
      created: !old,
    };
  });
}
function api_paySave(t, o, rid) {
  return timed_(rid, () => api_paySave_x_(t, o));
}

/* ---- accounts dashboard ---- */
function api_accDash(t, from, to) {
  const s = ses_(t);
  if (!can_(s, "accounts")) throw new Error("No access to Accounts.");
  if (typeof dashOk_ === "function" && !dashOk_(s, "acc"))
    throw new Error(
      "You do not have access to the Accounts dashboard. Ask the admin.",
    );
  const f = date_(from),
    e = date_(to);
  if (!f || !e) throw new Error("Choose a From and To date.");
  if (e < f) throw new Error("To date is before From date.");
  const day = 864e5,
    span = Math.round((e - f) / day) + 1;
  if (span > 1100) throw new Error("Choose a range of 3 years or less.");
  const pf = new Date(f.getTime() - span * day),
    pe = new Date(f.getTime() - day),
    K0 = dk_(f),
    K1 = dk_(e),
    P0 = dk_(pf),
    P1 = dk_(pe),
    mk = (k) => String(k).slice(0, 4) + "-" + String(k).slice(4, 6);
  const months = [];
  for (
    let d = new Date(f.getFullYear(), f.getMonth(), 1);
    d <= e && months.length < 37;
    d = new Date(d.getFullYear(), d.getMonth() + 1, 1)
  )
    months.push(d.getFullYear() + "-" + ("0" + (d.getMonth() + 1)).slice(-2));
  const M = {};
  months.forEach((m) => (M[m] = { m: m, pur: 0, rcv: 0 }));
  const L = accAll_().list;
  let tv = 0,
    rc = 0,
    bal = 0,
    due = 0,
    inP = 0,
    inPrev = 0,
    booked = 0,
    bookedPrev = 0,
    nP = 0;
  const kpL = [],
    st = { "Fully paid": 0, "Up to date": 0, "Payment due": 0 },
    stage = {},
    modes = {},
    recent = [],
    dueList = [],
    owe = [];
  const woff = { n: 0, v: 0, list: [] },
    hold = { n: 0, rcv: 0, tv: 0, inP: 0, nIn: 0, list: [] },
    bp = {
      parts: [],
      out: {},
      due: {},
      rows: [],
      age: ACC_AGE.map((b) => b[0]),
    };
  L.forEach((o) => {
    const c = o.c;
    if (c.woff) {
      woff.n++;
      woff.v += c.woff;
      woff.list.push({
        wo: o.wo,
        client: o.client,
        v: Math.round(c.woff),
        why: o.woffNote,
        on: o.woffOn,
      });
    }
    if (!o.hold) accByPart_(c, o, bp);
    if (o.hold) {
      const ip = o.pays.reduce((a, p) => {
        const k = dk_(p.dt);
        return k >= K0 && k <= K1 ? a + nv_(p.amt) : a;
      }, 0); /* token money that came in during the chosen period */
      hold.n++;
      hold.rcv += c.rcv;
      hold.tv += c.total;
      hold.inP += ip;
      if (Math.abs(ip) > 0.5) hold.nIn++;
      hold.list.push({
        wo: o.wo,
        client: o.client,
        rcv: c.rcv,
        inP: Math.round(ip),
        tv: c.total,
        since: o.holdOn,
        why: o.hold,
        last: o.last,
      });
      return;
    }
    tv += c.total;
    rc += c.rcv;
    bal += Math.max(0, c.bal);
    due += c.dueNow;
    if (st[c.status] != null) st[c.status]++;
    c.stages.forEach((x, i) => {
      if (x.pend > 0.5) {
        const k = accStageK_(x.l),
          g = (stage[k] = stage[k] || {
            v: 0,
            by: {},
            kp: {},
            due: 0,
            dkp: {},
          }),
          reached = i === 0 || !blank_(x.on);
        g.v += x.pend;
        g.by[x.l] = (g.by[x.l] || 0) + x.pend;
        if (reached) g.due += x.pend;
        (c.kpl || []).forEach((l, j) => {
          const v = (x.kp || [])[j] || 0;
          g.kp[l] = (g.kp[l] || 0) + v;
          if (reached) g.dkp[l] = (g.dkp[l] || 0) + v;
          if (kpL.indexOf(l) < 0) kpL.push(l);
        });
      }
    });
    const wk = dk_(o.woDt);
    if (wk >= K0 && wk <= K1) {
      booked += c.total;
      if (M[mk(wk)]) M[mk(wk)].pur += c.total;
    } else if (wk >= P0 && wk <= P1) bookedPrev += c.total;
    o.pays.forEach((p) => {
      const k = dk_(p.dt);
      if (k >= K0 && k <= K1) {
        inP += p.amt;
        nP++;
        if (M[mk(k)]) M[mk(k)].rcv += p.amt;
        modes[p.mode || "Other"] = (modes[p.mode || "Other"] || 0) + p.amt;
      } else if (k >= P0 && k <= P1) inPrev += p.amt;
      recent.push({
        dt: p.dt,
        k: k || 0,
        wo: o.wo,
        client: o.client,
        part: p.part,
        amt: p.amt,
        mode: p.mode,
      });
    });
    if (c.dueNow > 0.5)
      dueList.push({
        wo: o.wo,
        client: o.client,
        due: c.dueNow,
        stage: c.next ? c.next.l : "",
        last: o.last,
      });
    if (c.bal > 0.5)
      owe.push({ n: o.client + " (" + o.wo + ")", v: Math.round(c.bal) });
  });
  owe.sort((a, b) => b.v - a.v);
  dueList.sort((a, b) => b.due - a.due);
  recent.sort((a, b) => b.k - a.k);
  const top = owe.slice(0, 7);
  if (owe.length > 7)
    top.push({
      n: "Other (" + (owe.length - 7) + ")",
      v: owe.slice(7).reduce((a, x) => a + x.v, 0),
      other: 1,
    });
  const ord = [];
  accTerms_().forEach((t) =>
    t.stages.forEach((x) => {
      const k = accStageK_(x.l);
      if (ord.indexOf(k) < 0) ord.push(k);
    }),
  );
  const oi = (k) => {
      const i = ord.indexOf(k);
      return i < 0 ? 99 : i;
    },
    stL = Object.keys(stage).sort(
      (a, b) => oi(a) - oi(b) || stage[b].v - stage[a].v,
    );
  const stName = (k) =>
    Object.keys(stage[k].by).sort((a, b) => stage[k].by[b] - stage[k].by[a])[0]; // the name used for most of the money
  hold.rcv = Math.round(hold.rcv);
  hold.tv = Math.round(hold.tv);
  hold.inP = Math.round(hold.inP);
  hold.list.sort((a, b) => b.rcv - a.rcv);
  bp.parts.forEach((l) => {
    bp.out[l] = Math.round(bp.out[l] || 0);
    bp.due[l] = Math.round(bp.due[l] || 0);
  });
  bp.rows.sort((a, b) => b.bal - a.bal);
  woff.v = Math.round(woff.v);
  woff.list.sort((a, b) => b.v - a.v);
  return {
    from: fmtDate_(f),
    to: fmtDate_(e),
    prevFrom: fmtDate_(pf),
    prevTo: fmtDate_(pe),
    n: L.length - hold.n,
    hold: hold,
    woff: woff,
    byPart: bp,
    k: {
      tv: Math.round(tv),
      rc: Math.round(rc),
      bal: Math.round(bal),
      due: Math.round(due),
      pct: tv ? Math.round((rc / tv) * 1000) / 10 : 0,
      inP: Math.round(inP),
      nP: nP,
      booked: Math.round(booked),
    },
    prev: { inP: Math.round(inPrev), booked: Math.round(bookedPrev) },
    months: months.map((m) => ({
      m: m,
      pur: Math.round(M[m].pur),
      rcv: Math.round(M[m].rcv),
    })),
    owe: top,
    status: st,
    stages: stL.map((k) => {
      const g = stage[k],
        rd = (o) => {
          const r = {};
          kpL.forEach((l) => (r[l] = Math.round(o[l] || 0)));
          return r;
        };
      return {
        n: stName(k),
        v: Math.round(g.v),
        due: Math.round(g.due),
        kp: rd(g.kp),
        dkp: rd(g.dkp),
      };
    }),
    kpL: kpL,
    modes: Object.keys(modes)
      .map((m) => ({ n: m, v: Math.round(modes[m]) }))
      .sort((a, b) => b.v - a.v),
    recent: recent.slice(0, 8),
    dueList: dueList.slice(0, 8),
  };
}
/** Outstanding and Due now of one account split into its billing parts (K / P ...), for the dashboard tiles.
   Outstanding = each part's own balance, like the K / P "Balance Amt" row of the Excel (minus = paid extra in that part, e.g.
   Julka paid in P but K is pending). Due now = the account's Due now shared among the parts that are short of the stages reached. */
function accByPart_(c, o, bp) {
  if (!(c.dueNow > 0.5) && !(c.bal > 0.5))
    return; /* an over-paid account owes nothing - it counts 0 in Outstanding, like the tile */
  const reached =
    c.stages.reduce((a, x, i) => a + (i === 0 || x.on ? x.p : 0), 0) / 100;
  const share = (raw, tot) => {
    const s = raw.reduce((a, v) => a + v, 0);
    return raw.map((v) => (s > 0 && tot > 0 ? r2_((tot * v) / s) : 0));
  };
  const pb = c.parts.map((p) => p.bal),
    gap =
      c.bal > 0.5
        ? c.bal - pb.reduce((a, v) => a + v, 0)
        : 0; /* gap = money not booked to a part */
  const ro =
      c.bal > 0.5
        ? pb.map((v, i) => r2_(v + (i === 0 ? gap : 0)))
        : pb.map(() => 0),
    rd = share(
      c.parts.map((p) => Math.max(0, p.tot * reached - p.rcv)),
      Math.max(0, c.dueNow),
    );
  const row = {
    wo: o.wo,
    client: o.client,
    bal: c.bal > 0 ? c.bal : 0,
    dueNow: c.dueNow > 0 ? c.dueNow : 0,
    out: {},
    due: {},
  };
  c.parts.forEach((p, i) => {
    const l = String(p.l).toUpperCase();
    if (bp.parts.indexOf(l) < 0) bp.parts.push(l);
    bp.out[l] = (bp.out[l] || 0) + ro[i];
    bp.due[l] = (bp.due[l] || 0) + rd[i];
    row.out[l] = ro[i];
    row.due[l] = rd[i];
  });
  /* ageing: each unpaid stage is as old as the day it was reached (the first stage = the WO date); stages not reached yet = "Not due yet".
     The part split of each bucket follows the account's own K / P split of Due now (and of the rest for Not due yet). */
  const tk = todayKey_(),
    toD = (k) =>
      Date.UTC(Math.floor(k / 10000), (Math.floor(k / 100) % 100) - 1, k % 100),
    ag = ACC_AGE.map(() => 0);
  let old = 0;
  c.stages.forEach((x, i) => {
    if (!(x.pend > 0.5)) return;
    const reached = i === 0 || !blank_(x.on);
    if (!reached) {
      ag[0] += x.pend;
      return;
    }
    const k = dk_(x.on || o.woDt),
      d = k ? Math.max(0, Math.round((toD(tk) - toD(k)) / 864e5)) : 0;
    old = Math.max(old, d);
    ag[ACC_AGE.findIndex((b, j) => j > 0 && d >= b[1] && d <= b[2])] += x.pend;
  });
  const dn = Math.max(0, c.dueNow),
    nd = Math.max(0, row.bal - dn),
    sc =
      row.bal > 0
        ? row.bal /
          Math.max(
            row.bal,
            ag.reduce((a, v) => a + v, 0),
          )
        : 0;
  row.ag = ag.map((v) => r2_(v * sc));
  row.old = old;
  row.agp = {};
  c.parts.forEach((p, i) => {
    const l = String(p.l).toUpperCase(),
      fd = dn > 0.5 ? Math.max(0, rd[i]) / dn : 0,
      fo = nd > 0.5 ? Math.max(0, ro[i] - rd[i]) / nd : 0;
    row.agp[l] = row.ag.map((v, j) => r2_(v * (j === 0 ? fo : fd)));
  });
  bp.rows.push(row);
}
const ACC_AGE = [
  ["Not due yet", -1, -1],
  ["0 - 30 days", 0, 30],
  ["31 - 60 days", 31, 60],
  ["61 - 90 days", 61, 90],
  ["91 - 180 days", 91, 180],
  ["Over 180 days", 181, 1e9],
];
/** Accounts to choose from in the payment form, with the balance of each billing part. */
function api_accPick(t) {
  access_(t, "payments");
  return accAll_().list.map((o) => ({
    wo: o.wo,
    client: o.client,
    bal: o.c.bal,
    total: o.c.total,
    parts: o.c.parts.map((p) => ({ l: p.l, bal: p.bal, tot: p.tot })),
  }));
}

/* ---- Import the accounts Excel (one tab per project, e.g. J246) ----
   The browser reads the file and sends each tab as an account + its payments. Nothing is saved until every number
   the app works out matches the Excel's own totals (project value, K / P, stages, received, balance). */
function api_accImport(t, items, commit, update, rid) {
  return timed_(rid, () => {
    access_(t, "accounts");
    access_(t, "payments");
    const s = ses_(t);
    if (!Array.isArray(items) || !items.length)
      throw new Error("No projects found in the file.");
    if (items.length > 300)
      throw new Error("Import up to 300 projects at a time.");
    const have = {};
    accAll_().list.forEach((o) => (have[lc_(o.wo)] = o));
    const woc = {};
    try {
      const W = raw_("wos"),
        w = ix_(W);
      W.d.forEach((r) => {
        const k = lc_(w(r, "WO No"));
        if (k && !woc[k]) woc[k] = String(w(r, "Client")).trim();
      });
    } catch (e) {}
    const out = items.map((it) => {
      if (!String(it.client || "").trim()) {
        const c = woc[lc_(it.wo)] || (have[lc_(it.wo)] || {}).client;
        it.warn = (it.warn || []).slice();
        if (c) {
          it.client = c;
          it.warn.push(
            "Client name taken from " +
              (woc[lc_(it.wo)] ? "Work Orders" : "the account in the app") +
              ".",
          );
        } else {
          it.client = String(it.wo || "");
          it.warn.push(
            "No client name in this tab - saved as " +
              it.wo +
              "; edit the account to type the name.",
          );
        }
      }
      const r = {
        wo: String(it.wo || "").trim(),
        client: String(it.client || "").trim(),
        src: String(it.src || ""),
        ok: false,
        errors: [],
        warn: (it.warn || []).slice(0, 12),
      };
      try {
        if (!r.wo) throw new Error("No WO No (tab name).");
        if (!r.client) throw new Error("Client name not found.");
        const P = accPrep_(Object.assign({}, it)),
          c = P.c,
          pays = (it.pays || []).map((p, i) => {
            const dt = date_(p.dt);
            if (!dt)
              throw new Error(
                "Payment " + (i + 1) + ": date missing or not a date.",
              );
            if (dk_(dt) > todayKey_())
              throw new Error(
                "Payment " +
                  (i + 1) +
                  ": date " +
                  fmtDate_(dt) +
                  " is in the future.",
              );
            const amt = num_(
              String(p.amt).replace(/,/g, ""),
              "Payment " + (i + 1) + " amount",
            );
            if (!amt) throw new Error("Payment " + (i + 1) + ": amount is 0.");
            if (!c.split.some((x) => lc_(x.l) === lc_(p.part)))
              throw new Error(
                "Payment " +
                  (i + 1) +
                  ": part " +
                  p.part +
                  " is not " +
                  c.split.map((x) => x.l).join(" / ") +
                  ".",
              );
            return {
              dt: dt,
              part: String(p.part).toUpperCase(),
              amt: amt,
              who: txt_(p.who, 80).trim(),
              rem: txt_(p.rem, 200).trim(),
            };
          });
        const M = accCalc_(
          c,
          pays.map((p) => ({ part: p.part, amt: p.amt })),
        );
        r.app = {
          total: M.total,
          rcv: M.rcv,
          bal: M.bal,
          parts: M.parts.map((x) => x.tot),
          stages: M.stages.map((x) => x.pay),
          prods: M.products.map((x) => x.tot),
        };
        r.term = P.tm ? P.tm.id : "Custom";
        r.pays = pays.length;
        r.products = c.products.map((x) => x.n).join(", ");
        r.split = accSplitTxt_(M.parts);
        /* compare with the totals written in the Excel itself */
        const X = it.excel || {},
          d = (a, b, lab) => {
            if (b == null || b === "") return;
            if (Math.abs(nv_(a) - nv_(b)) > 1)
              r.errors.push(
                lab + ": app " + inrTxt_(a) + " but Excel " + inrTxt_(b),
              );
          };
        /* the K / P block (Project Value, Received, Balance Amt) is what the ageing uses - it must match to the rupee.
           The product table on top is only checked for a warning: in some tabs it was not updated after the K / P block was. */
        const tot = X.total2 != null && X.total2 !== "" ? X.total2 : X.total;
        d(M.total, tot, "Project value");
        d(M.rcv, X.rcv, "Received");
        d(M.bal, X.bal, "Balance");
        (X.parts || []).forEach((v, i) =>
          d(
            M.parts[i] && M.parts[i].tot,
            v,
            (M.parts[i] ? M.parts[i].l : "Part " + (i + 1)) + " value",
          ),
        );
        (X.pbal || []).forEach((v, i) =>
          d(
            M.parts[i] && M.parts[i].bal,
            v,
            (M.parts[i] ? M.parts[i].l : "Part " + (i + 1)) + " balance",
          ),
        );
        (X.stages || []).forEach((v, i) =>
          d(
            M.stages[i] && M.stages[i].pay,
            v,
            (M.stages[i] ? M.stages[i].l : "Stage " + (i + 1)) + " payable",
          ),
        );
        if (
          X.total2 != null &&
          X.total2 !== "" &&
          X.total != null &&
          X.total !== "" &&
          Math.abs(nv_(X.total) - nv_(X.total2)) > 1
        )
          r.warn.push(
            "Top table of the tab says " +
              inrTxt_(X.total) +
              " but the K / P block says " +
              inrTxt_(X.total2) +
              " - the K / P block is used.",
          );
        const ex = have[lc_(r.wo)];
        r.exists = !!ex;
        if (ex) {
          const k = {};
          ex.pays.forEach((p) => {
            const key =
              dk_(p.dt) + "|" + lc_(p.part) + "|" + Math.round(p.amt * 100);
            k[key] = (k[key] || 0) + 1;
          });
          r.newPays = pays.filter((p) => {
            const key =
              dk_(p.dt) + "|" + lc_(p.part) + "|" + Math.round(p.amt * 100);
            if (k[key]) {
              k[key]--;
              return false;
            }
            return true;
          }).length;
        } else r.newPays = pays.length;
        r.ok = !r.errors.length;
        r._c = c;
        r._pays = pays;
        r._term = P.tm ? P.tm.id : "Custom";
        r._it = it;
      } catch (e) {
        r.errors.push(e.message);
      }
      return r;
    });
    const strip = () =>
      out.map((r) => {
        const o = Object.assign({}, r);
        delete o._c;
        delete o._pays;
        delete o._term;
        delete o._it;
        return o;
      });
    if (!commit) return { rows: strip() };
    const go = out.filter((r) => r.ok && (!r.exists || update));
    if (!go.length) return { rows: strip(), done: 0, pays: 0 };
    let nPay = 0;
    locked_(function () {
      const sh = accSheet_("accounts"),
        h = hdrs_(sh),
        f = INV_CFG.firstDataRow,
        col = (n) => h.indexOf(n),
        n = sh.getLastRow() - f + 1;
      const ids =
        n > 0
          ? sh
              .getRange(f, col("WO No") + 1, n, 1)
              .getDisplayValues()
              .map((x) => lc_(x[0]))
          : [];
      let next = nextEmptyRow_(sh, "WO No");
      const now = new Date(),
        news = [];
      go.forEach((r) => {
        const c = r._c,
          it = r._it,
          at = ids.indexOf(lc_(r.wo)),
          M = accCalc_(c, []);
        const row = at >= 0 ? f + at : next++;
        const old =
          at >= 0 ? sh.getRange(row, 1, 1, h.length).getValues()[0] : null;
        const o = h.map((x, i) => (old ? old[i] : "")),
          put = (k, v) => {
            const i = col(k);
            if (i >= 0) o[i] = v;
          };
        put("WO No", r.wo);
        put("Client", txt_(it.client, 120));
        put("Site", txt_(it.site, 300));
        put(
          "WO Dt",
          it.woDt ? date_(it.woDt) || "" : old ? o[col("WO Dt")] : "",
        );
        put("Products", JSON.stringify(c.products));
        put("Additional", c.add);
        put("Discount", c.disc);
        put("Split", JSON.stringify(c.split));
        put("Payment terms", r._term);
        put("Milestones", JSON.stringify(c.stages));
        put("Product value", M.net);
        put("Taxes", M.taxes);
        put("Project value", M.total);
        put(
          "Notes",
          old ? o[col("Notes")] : "Imported from Excel (" + r.src + ")",
        );
        if (!old) {
          put("Created by", s.u);
          put("Created on", now);
        } else put("Updated on", now);
        news.push({ row: row, vals: o });
      });
      const maxRow = Math.max.apply(
        null,
        news.map((x) => x.row),
      );
      if (maxRow > sh.getMaxRows())
        sh.insertRowsAfter(sh.getMaxRows(), maxRow - sh.getMaxRows() + 20);
      news.forEach((x) => {
        sh.getRange(x.row, col("WO No") + 1).setNumberFormat("@");
        sh.getRange(x.row, 1, 1, h.length).setValues([x.vals]);
      });
      /* payments: only the ones not already there (same date + part + amount), so importing twice never doubles them */
      const ps = accSheet_("payments"),
        ph = hdrs_(ps),
        pc = (k) => ph.indexOf(k),
        rows = [];
      go.forEach((r) => {
        const ex = have[lc_(r.wo)],
          k = {};
        if (ex)
          ex.pays.forEach((p) => {
            const key =
              dk_(p.dt) + "|" + lc_(p.part) + "|" + Math.round(p.amt * 100);
            k[key] = (k[key] || 0) + 1;
          });
        r._pays.forEach((p) => {
          const key =
            dk_(p.dt) + "|" + lc_(p.part) + "|" + Math.round(p.amt * 100);
          if (k[key]) {
            k[key]--;
            return;
          }
          const v = ph.map(() => ""),
            put = (n, x) => {
              const i = pc(n);
              if (i >= 0) v[i] = x;
            };
          put("Payment Dt", p.dt);
          put("WO No", r.wo);
          put("Client", txt_(r.client, 120));
          put("Part", p.part);
          put("Amount", p.amt);
          put("Mode", "Other");
          put("Paid by", p.who);
          put(
            "Remarks",
            (p.rem ? p.rem + " - " : "") +
              "Imported from Excel (" +
              r.src +
              ")",
          );
          put("Entered by", s.u);
          put("Entered on", now);
          rows.push(v);
        });
      });
      if (rows.length) {
        const idc = pc("Payment ID"),
          idl = nextIds_("payments", rows.length);
        rows.forEach((v, i) => (v[idc] = idl[i]));
        const pr = nextEmptyRow_(ps, "Payment ID");
        if (pr + rows.length > ps.getMaxRows())
          ps.insertRowsAfter(ps.getMaxRows(), rows.length + 20);
        ps.getRange(pr, pc("WO No") + 1, rows.length, 1).setNumberFormat("@");
        ps.getRange(pr, 1, rows.length, ph.length).setValues(rows);
      }
      nPay = rows.length;
      bust_(["accounts", "payments"]);
    });
    return { rows: strip(), done: go.length, pays: nPay };
  });
}

/* =====================================================================
 * WON DEALS -> ADVANCE -> PROJECT NO -> DESIGN (the end of the CRM deal flow, see CRM.gs)
 * Accounts see every won deal that has no project yet. "Advance received" does, in this order:
 *   1. makes the client account (key = the new Project No, value = the accepted PI's amount before tax, chosen payment terms)
 *   2. records the advance as its first payment
 *   3. writes the project rows (the old Work Orders tab - kept in the background for Design, BOM and Production)
 *   4. marks the lead "Project issued"; the browser then asks for the design task (Task Manager -> Design lead).
 * Project No = <year>-J<running number> (2026-J250). The running number starts at 250 (Admin can change the next number).
 * ===================================================================== */
const PROJ_PREFIX = "J",
  PROJ_FIRST = 250;
function projNextN_() {
  return Math.max(
    1,
    Number(PropertiesService.getScriptProperties().getProperty("PROJ_NEXT")) ||
      PROJ_FIRST,
  );
}
/** Running number inside a Project No in any of its forms: J249, J0001, J219 W, 2026-J250, JR-2026-250 -> 249, 1, 219, 250, 250 (0 = not a project number). */
function projNum_(k) {
  const v = String(k == null ? "" : k)
      .trim()
      .toUpperCase()
      .replace(/^20\d\d\s*-\s*/, ""),
    m = v.match(/^JR?\s*-?\s*(?:20\d\d\s*-\s*)?0*(\d{1,6})(?!\d)/);
  return m ? Number(m[1]) : 0;
}
/** Numbers already used by a project anywhere (accounts, payments, project rows, BOM) - "J249" and "2026-J249" are the same number. */
function projTaken_() {
  const set = {};
  MEMO_ = {};
  const add = (v) => {
    const n = projNum_(v);
    if (n) set[n] = 1;
  };
  try {
    const A = raw_("accounts"),
      g = ix_(A);
    A.d.forEach((r) => add(g(r, "WO No")));
  } catch (e) {
    /* no accounts yet */
  }
  try {
    const P = raw_("payments"),
      g = ix_(P);
    P.d.forEach((r) => add(g(r, "WO No")));
  } catch (e) {
    /* no payments yet */
  }
  try {
    const W = raw_("wos"),
      g = ix_(W);
    W.d.forEach((r) => {
      add(g(r, "WO No"));
      add(g(r, "Project No"));
    });
  } catch (e) {
    /* no project rows yet */
  }
  return set;
}
/** The next free Project No (not saved - the counter moves on only when the project is really made). */
function projPeek_() {
  const y = Utilities.formatDate(new Date(), BIZ_TZ, "yyyy"),
    taken = projTaken_();
  let n = projNextN_(),
    k;
  while (taken[n] && n < 1e6) n++;
  k = y + "-" + PROJ_PREFIX + String(n).padStart(3, "0");
  n++;
  return { no: k, n: n - 1 };
}
function api_accWon(t) {
  access_(t, "accounts");
  const s = ses_(t),
    d = accDefaults_();
  return {
    list: crmWonWaiting_(),
    next: projPeek_().no,
    nextN: projNextN_(),
    admin: s.m.indexOf("Admin") >= 0,
    terms: d.terms,
    term: d.term,
    split: d.split,
    modes: PAY_MODES,
    tm: tmOn_(),
  };
}
/** Admin: the running number of the next Project No (e.g. 250 -> 2026-J250). */
function api_projNext(t, n) {
  admin_(t);
  n = Math.floor(Number(n));
  if (!(n > 0 && n < 1e6)) throw new Error("Enter a number like 250.");
  PropertiesService.getScriptProperties().setProperty("PROJ_NEXT", String(n));
  return { next: projPeek_().no, nextN: n };
}
/** o = {id, amt, dt, mode, ref, rem, part, term, val, site, products [{n, v}], add, disc, partPay} - products / add / disc as on the New client form (filled from the PI) */
function api_accAdvance_x_(t, o) {
  access_(t, "accounts");
  const s = ses_(t);
  o = o || {};
  needNE_(t, "accounts", false);
  const id = String(o.id || "")
      .trim()
      .toUpperCase(),
    L = crmWonWaiting_().find((x) => x.id === id);
  if (!L)
    throw new Error(
      "Deal " +
        id +
        " is not waiting for an advance any more - it may already have a project.",
    );
  const amt = num_(
    String(o.amt == null ? "" : o.amt).replace(/,/g, ""),
    "Advance amount",
  );
  if (!(amt > 0)) throw new Error("Enter the advance amount received.");
  const N0 = (v, lab) => {
    v = String(v == null ? "" : v)
      .replace(/,/g, "")
      .trim();
    return v === "" ? 0 : num_(v, lab);
  };
  const PR = (Array.isArray(o.products) ? o.products : [])
    .map((p, i) => ({
      n: txt_(p && p.n, 80).trim(),
      qty: txt_(p && p.qty, 20),
      v: N0(p && p.v, "Product " + (i + 1) + " value"),
    }))
    .filter((p) => p.n || p.v);
  PR.forEach((p, i) => {
    if (!p.n) throw new Error("Product " + (i + 1) + ": choose the product.");
    if (p.v < 0) throw new Error(p.n + ": value cannot be negative.");
  });
  const addV = N0(o.add, "Additional figure"),
    discV = N0(o.disc, "Discount");
  const val = PR.length
    ? r2_(PR.reduce((a, p) => a + p.v, 0) + addV - discV)
    : num_(
        String(o.val == null ? "" : o.val).replace(/,/g, ""),
        "Project value",
      );
  if (!(val > 0)) throw new Error("Enter the product values (before tax).");
  if (!date_(o.dt)) throw new Error("Enter the date the advance was received.");
  if (PAY_MODES.indexOf(String(o.mode || "")) < 0)
    throw new Error("Choose how the advance was paid.");
  const types = String(L.type || "")
      .split(/[+,]/)
      .map((x) => x.trim())
      .filter(Boolean),
    prods = types.length ? types : ["Interior work"];
  const proj = projPeek_(),
    no = proj.no;
  /* 1. client account (its own checks: payment terms, split ...) */
  const D = accDefaults_();
  api_accSave_x_(t, {
    wo: no,
    client: L.client,
    site: txt_(o.site || L.site, 300),
    phone: L.phone,
    sales: L.owner,
    woDt: o.dt,
    term: o.term || D.term,
    split: D.split,
    products: PR.length ? PR : [{ n: prods.join(" + "), qty: "", v: val }],
    add: PR.length ? addV : "",
    disc: PR.length ? discV : "",
    notes:
      "Lead " +
      L.id +
      (L.pi ? " - PI " + L.pi + " v" + (L.ver || 1) : "") +
      " - advance confirmed by " +
      s.u,
  });
  PropertiesService.getScriptProperties().setProperty(
    "PROJ_NEXT",
    String(proj.n + 1),
  );
  /* 2. the advance = first payment */
  const acc = accAll_().list.find((x) => lc_(x.wo) === lc_(no)),
    part =
      acc &&
      (acc.c.parts.find((p) => lc_(p.l) === lc_(o.part)) || acc.c.parts[0]);
  api_paySave_x_(t, {
    wo: no,
    part: part ? part.l : "",
    dt: o.dt,
    amt: amt,
    mode: o.mode,
    who: L.client,
    ref: o.ref,
    rem: txt_(o.rem, 200) || (o.partPay ? "Advance (part)" : "Advance"),
    over: true,
  });
  /* 3 + 4. project rows (for Design / BOM / Production) and the lead */
  const tm = tmOn_();
  locked_(function () {
    const sh = woSheet_(),
      hd = hdrs_(sh),
      today = today_();
    const rows = prods.map((p) => {
      const r = hd.map(() => ""),
        put = (n, v) => {
          const i = hd.indexOf(n);
          if (i >= 0) r[i] = v;
        };
      put("WO No", no);
      put("WO No status", "Pending");
      put("WO Dt", date_(o.dt) || today);
      put("Client", L.client);
      put("Project No", no);
      put("Product", p);
      put("Qty", 1);
      put("Priority", "Normal");
      put("Status", "Project no issued");
      put("Notes", L.note || "");
      put("Created by", s.u);
      put("Created on", fmtDate_(today));
      put("Production sync", tm ? "Waiting for design" : "Waiting for BOM");
      put("Design", tm ? "Sending to design" : "");
      put("Inquiry ID", L.id);
      put("Sales person", L.owner);
      put("Quotation#", L.pi || "");
      put("Phone#", L.phone);
      put("Grand total", L.grand || "");
      return r;
    });
    const start = Math.max(INV_CFG.firstDataRow, sh.getLastRow() + 1);
    if (start + rows.length - 1 > sh.getMaxRows())
      sh.insertRowsAfter(sh.getMaxRows(), rows.length + 50);
    sh.getRange(start, 1, rows.length, hd.length).setValues(rows);
    const ps = crmEnsure_(),
      C = crmFind_(L.id);
    crmPut_(ps, C.r[0], {
      "Work Order": no,
      "Project No": no,
      "Deal flow": CRM_FLOW.PROJ,
      "Deal flow note":
        "Advance " + inrTxt_(amt) + " on " + fmtDate_(date_(o.dt)) + " - " + no,
      "Last activity": crmNow_(),
    });
    crmLog_(
      L.id,
      "Advance",
      "Accounts confirmed the advance of " +
        inrTxt_(amt) +
        " (" +
        o.mode +
        ") - Project No " +
        no +
        " issued" +
        (tm ? ", design task going to the Design lead" : ""),
      s.u,
      C.lead.stage,
    );
    bust_(["wos", "projects", "crm"]);
  });
  return {
    proj: no,
    id: L.id,
    client: L.client,
    amt: amt,
    design: tm,
    part: !!o.partPay,
  };
}
function api_accAdvance(t, o, rid) {
  return timed_(rid, () => api_accAdvance_x_(t, o));
}
/** Right after the advance: the design task for the Design lead (Task Manager). Runs in the background - the screen does not wait. */
function api_accDesign(t, proj, rid) {
  return timed_(rid, () => {
    access_(t, "accounts");
    return woDesign_(String(proj || "").trim());
  });
}

/* ---------- Due now: BOM publish guard + the sales person's bell ----------
 * A BOM is published only when the client's Due now (Client Accounts) is clear. A refused publish is remembered (BOM_BLK)
 * so the sales person sees it in the bell; it drops off by itself once Accounts record the payment. */
function accKey_(s) {
  return lc_(String(s == null ? "" : s))
    .replace(/^20\d\d\s*-\s*/, "")
    .replace(/[^a-z0-9]/g, "");
} // "2026-J250" = "J250" = "j 250"
function accInr_(n) {
  n = Math.round(Number(n) || 0);
  const neg = n < 0,
    a = String(Math.abs(n)),
    l = a.slice(-3),
    r = a.slice(0, -3);
  return (
    (neg ? "-" : "") +
    "₹" +
    (r ? r.replace(/\B(?=(\d{2})+(?!\d))/g, ",") + "," : "") +
    l
  );
}
/** Due now of the client account for a Project No (or WO No); null when there is no client account for it. */
function accDueOf_(proj) {
  const k = accKey_(proj);
  if (!k) return null;
  const a = accAll_().list.find((o) => accKey_(o.wo) === k);
  if (!a) return null;
  return {
    wo: a.wo,
    client: a.client,
    sales: a.sales,
    phone: a.phone,
    due: a.c.hold ? 0 : r2_(a.c.dueNow),
    stage: a.c.next ? String(a.c.next.l) : "",
    hold: !!a.c.hold,
  };
}
function bomBlk_() {
  try {
    return JSON.parse(
      PropertiesService.getScriptProperties().getProperty("BOM_BLK") || "{}",
    );
  } catch (e) {
    return {};
  }
}
function bomBlkAdd_(o) {
  const m = bomBlk_();
  m[accKey_(o.wo)] = { wo: o.wo, bom: o.bom, by: o.by, t: Date.now() };
  Object.keys(m)
    .sort((a, b) => m[b].t - m[a].t)
    .slice(60)
    .forEach((k) => delete m[k]);
  PropertiesService.getScriptProperties().setProperty(
    "BOM_BLK",
    JSON.stringify(m),
  );
  bellPing_();
}
/** "Something for the bell changed" - the browsers' live check sees it within seconds. */
function bellPing_() {
  try {
    CacheService.getScriptCache().put("v_bell", String(Date.now()), 21600);
  } catch (e) {
    /* ignore */
  }
}
/** Bell: clients of this sales person with money due now (BOM waiting first). Admin also sees every BOM that is waiting for a payment. */
function api_bell(t) {
  const s = ses_(t),
    me = lc_(s.u),
    admin = (s.m || []).indexOf("Admin") >= 0,
    B = bomBlk_(),
    out = [];
  const mine = (v) => {
    v = lc_(String(v || "").trim());
    return (
      !!v &&
      (v === me || v.split(/\s+/)[0] === me || v.replace(/\s+/g, "") === me)
    );
  };
  let A;
  try {
    A = accAll_().list;
  } catch (e) {
    return { n: 0, items: [] };
  }
  A.forEach((o) => {
    if (o.c.hold || !(o.c.dueNow > 0.5)) return;
    const b = B[accKey_(o.wo)],
      my = mine(o.sales);
    if (!my && !(admin && b)) return;
    out.push({
      k: b ? "bom" : "due",
      wo: o.wo,
      client: o.client,
      phone: o.phone,
      sales: o.sales,
      due: Math.round(o.c.dueNow),
      stage: o.c.next ? String(o.c.next.l) : "",
      bom: b ? b.bom : "",
      bby: b ? String(b.by || "") : "",
      bt: b ? b.t : 0,
      last: o.last,
      mine: my,
    });
  });
  out.sort((a, b) => b.bt - a.bt || b.due - a.due);
  return { n: out.length, items: out.slice(0, 60) };
}

/* ---------- Work Order number: given automatically when the BOM of a project is published ----------
 * Until then the project is known by its Project No (2026-J250) - in BOM, Accounts, Sales CRM and the design task.
 * On publish: next WO number (after the highest WO# used so far) -> BOM lines, project rows, Sales CRM lead,
 * client account (Work Order column) and the Task Manager design task. Runs inside the publish lock. */
function woNextNo_() {
  let max =
    Number(PropertiesService.getScriptProperties().getProperty("seq_wo")) || 0;
  const num = (v) => {
    v = String(v == null ? "" : v).trim();
    return /^\d{3,7}$/.test(v) ? Number(v) : 0;
  };
  try {
    const P = list_("prod"),
      wi = P.h.indexOf("WO#") + 1;
    P.d.forEach((r) => {
      max = Math.max(max, num(r[wi]));
    });
  } catch (e) {
    /* no BOM yet */
  }
  try {
    const W = raw_("wos"),
      g = ix_(W);
    W.d.forEach((r) => {
      max = Math.max(max, num(g(r, "WO No")));
    });
  } catch (e) {
    /* no project rows */
  }
  try {
    const A = raw_("accounts"),
      g = ix_(A);
    A.d.forEach((r) => {
      max = Math.max(max, num(g(r, "Work Order")));
    });
  } catch (e) {
    /* no accounts */
  }
  const n = max + 1;
  PropertiesService.getScriptProperties().setProperty("seq_wo", String(n));
  return String(n);
}
/** A BOM keyed by a Project No that has no WO number yet? (project rows marked Pending, or a client account with that Project No) */
function woNeedsNo_(key) {
  key = String(key || "").trim();
  if (!key || /^\d+$/.test(key)) return false;
  const W = raw_("wos"),
    g = ix_(W),
    mine = W.d.filter((r) => mk_(g(r, "WO No")) === mk_(key));
  if (mine.length)
    return /^pending/i.test(String(g(mine[0], "WO No status") || ""));
  return (
    projNum_(key) > 0 &&
    !!accAll_().list.find((o) => mk_(o.wo) === mk_(key) && !o.wono)
  );
}
/** Gives the WO number to project `proj` and writes it everywhere (caller holds the lock). Returns the new WO number. */
function woGiveNo_(proj, by) {
  const no = woNextNo_(),
    when = fmtDate_(today_()),
    ss = SpreadsheetApp.getActive();
  // 1. project rows (Work Orders tab)
  {
    const sh = woSheet_(),
      hd = hdrs_(sh),
      cW = hd.indexOf("WO No") + 1,
      cS = hd.indexOf("WO No status") + 1,
      cP = hd.indexOf("Project No") + 1,
      W = raw_("wos"),
      g = ix_(W);
    W.d
      .filter((r) => mk_(g(r, "WO No")) === mk_(proj))
      .forEach((r) => {
        sh.getRange(r[0], cW).setValue(no);
        if (cS)
          sh.getRange(r[0], cS).setValue(
            "Given " + when + " - BOM published by " + by,
          );
        if (cP && !String(g(r, "Project No") || "").trim())
          sh.getRange(r[0], cP).setValue(proj);
      });
  }
  // 2. BOM lines keep the Project No; their WO# becomes the WO number. 3. Sales CRM lead: Work Order = WO number (Project No column keeps the project)
  {
    const sh = ss.getSheetByName(INV_CFG.productionSheet),
      cW = headerIndex_(sh, INV_CFG.woHeader),
      cP = headerIndex_(sh, "Project No"),
      f = INV_CFG.firstDataRow,
      n = sh.getLastRow() - f + 1;
    if (cP && n > 0) {
      const w = sh.getRange(f, cW, n, 1).getValues(),
        pr = sh.getRange(f, cP, n, 1),
        pv = pr.getValues();
      let hit = 0;
      w.forEach((x, i) => {
        if (mk_(x[0]) === mk_(proj) && !String(pv[i][0] || "").trim()) {
          pv[i][0] = proj;
          hit++;
        }
      });
      if (hit) pr.setValues(pv);
    }
  }
  {
    const ps = projSheet_();
    ensureCols_(ps, ["Project No"]);
    const cWo = headerIndex_(ps, "Work Order"),
      cPn = headerIndex_(ps, "Project No"),
      f = INV_CFG.firstDataRow,
      n = ps.getLastRow() - f + 1;
    if (cWo && cPn && n > 0) {
      const a = ps.getRange(f, cWo, n, 1).getValues(),
        b = ps.getRange(f, cPn, n, 1),
        bv = b.getValues();
      let hit = 0;
      a.forEach((x, i) => {
        if (mk_(x[0]) === mk_(proj) && !String(bv[i][0] || "").trim()) {
          bv[i][0] = proj;
          hit++;
        }
      });
      if (hit) b.setValues(bv);
    }
  }
  woRenameRefs_(proj, no);
  // 4. client account
  {
    const sh = accSheet_("accounts"),
      A = raw_("accounts"),
      g = ix_(A),
      c = headerIndex_(sh, "Work Order");
    if (c)
      A.d
        .filter((r) => mk_(g(r, "WO No")) === mk_(proj))
        .forEach((r) => sh.getRange(r[0], c).setValue(no));
  }
  bust_(["wos", "prod", "projects", "crm", "accounts"]);
  return no;
}
/** After a publish: the design task in the Task Manager gets the WO number too (background - the screen does not wait). */
function api_woTmRename(t, proj, no, rid) {
  return timed_(rid, () => {
    const s = ses_(t);
    if (!can_(s, "prod") && !can_(s, "wos")) throw new Error("No access.");
    proj = String(proj || "").trim();
    no = String(no || "").trim();
    if (!proj || !no || !tmOn_()) return { ok: false, off: !tmOn_() };
    try {
      const r = tmCall_({ a: "rename", from: proj, to: no });
      return { ok: true, r: r };
    } catch (e) {
      return { ok: false, error: String(e.message || e).slice(0, 200) };
    }
  });
}
