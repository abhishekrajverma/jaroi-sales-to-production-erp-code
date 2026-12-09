/* Inward.gs - Material Inward for the accounts team + inventory value.
   Same Apps Script project as Code.gs: all files share one global scope. Nothing here runs at load time.
   - Material Inward screen (Accounts): every receipt with the invoice first - Invoice#, Vendor, Arrived on, Product, Qty, Rate, Amount.
   - Rates: a receipt's own Rate (from the invoice) wins, else the rate on its PO line. Materials that were bought outside the ERP
     have no PO, so accounts type the invoice rate here. Stock that was there before the ERP gets an Opening rate.
   - Inventory value = On-hand x average cost (Code.gs rates_). */

const IN_HEAD = [
  "Invoice#",
  "Vendor",
  "Arrived on",
  "Product",
  "Details",
  "Material ID",
  "Qty",
  "Unit",
  "Rate",
  "Amount",
  "Rate from",
  "JC PO#",
  "Receipt ID",
  "Received by",
  "Godown / location",
  "Remarks",
];

function inMatParts_(id) {
  const M = mat_(),
    r = M.map.get(mk_(id));
  if (!r) return { p: "", d: "", u: "" };
  const v = (h) =>
    M.cols[h] ? String(r[M.cols[h]] == null ? "" : r[M.cols[h]]).trim() : "";
  const ok = (x) => x && !/^[-.]+$/.test(x);
  return {
    p: v("Product"),
    d: ["Finish", "Thickness", "Size", "Brand"].map(v).filter(ok).join(" - "),
    u: v("Unit"),
  };
}
function inPoVendor_() {
  if (MEMO_.inpov) return MEMO_.inpov;
  const m = {};
  po_().forEach((o) => {
    if (o.jc && o.vendor && !m[lc_(o.jc)])
      m[lc_(o.jc)] = String(o.vendor).trim();
  });
  return (MEMO_.inpov = m);
}
/** The screen: newest arrival first. Row id = the Receipts sheet row. */
function inwardView_() {
  const T = raw_("receipts"),
    g = ix_(T),
    pv = inPoVendor_(),
    d = [];
  T.d.forEach((r) => {
    const id = String(g(r, "Material ID")).trim();
    if (!id && blank_(g(r, "Receipt Dt"))) return;
    const q = nv_(g(r, "Recd Qty")),
      jc = String(g(r, "JC PO#")).trim(),
      m = inMatParts_(id),
      rr = rcvRowRate_(g, r);
    d.push([
      r[0],
      String(g(r, "Invoice#")).trim(),
      String(g(r, "Vendor")).trim() || pv[lc_(jc)] || "",
      String(g(r, "Receipt Dt")).trim(),
      m.p || (hasMat_(id) ? "" : "Not in Materials"),
      m.d,
      id,
      NUM_(q),
      m.u,
      rr ? NUM_(rr.rate) : "",
      rr ? NUM_(r2_(rr.rate * q)) : "",
      rr ? rr.src : "Rate missing",
      jc,
      String(g(r, "Receipt ID")).trim(),
      String(g(r, "Received by")).trim(),
      String(g(r, "Godown / location")).trim(),
      String(g(r, "Remarks")).trim(),
    ]);
  });
  d.sort((a, b) => (dk_(b[3]) || 0) - (dk_(a[3]) || 0) || b[0] - a[0]);
  return { h: IN_HEAD.slice(), d: d };
}

/* ---------- who may type rates ---------- */
function inCan_(t) {
  const s = ses_(t);
  if (!can_(s, "inward") && !canEdit_(s, "receipts"))
    throw new Error("You do not have access to Material Inward.");
  return s;
}

/** Everything still without a rate, plus the inventory value. all = also lines that have a rate (to correct one). */
function api_inMissing(t, all) {
  inCan_(t);
  const T = raw_("receipts"),
    g = ix_(T),
    pv = inPoVendor_(),
    rcv = [];
  T.d.forEach((r) => {
    const id = String(g(r, "Material ID")).trim();
    if (!id) return;
    const rr = rcvRowRate_(g, r);
    if (rr && !all) return;
    const m = inMatParts_(id),
      sg = rates_()[mk_(id)],
      q = nv_(g(r, "Recd Qty"));
    rcv.push({
      row: r[0],
      rid: String(g(r, "Receipt ID")).trim(),
      dt: String(g(r, "Receipt Dt")).trim(),
      inv: String(g(r, "Invoice#")).trim(),
      vendor: String(g(r, "Vendor")).trim() || pv[lc_(g(r, "JC PO#"))] || "",
      jc: String(g(r, "JC PO#")).trim(),
      mat: id,
      name: m.p,
      det: m.d,
      unit: m.u,
      q: q,
      rate: rr ? rr.rate : "",
      src: rr ? rr.src : "",
      own: nv_(g(r, "Rate")) > 0 ? nv_(g(r, "Rate")) : "",
      sug: sg ? sg.rate : "",
      sugsrc: sg ? sg.src : "",
    });
  });
  rcv.sort((a, b) => (dk_(b.dt) || 0) - (dk_(a.dt) || 0) || b.row - a.row);
  const O = raw_("opening"),
    go = ix_(O),
    open = [];
  O.d.forEach((r) => {
    const id = String(go(r, "Material ID")).trim(),
      q = nv_(go(r, "Opening Qty (verified)")),
      rt = nv_(go(r, "Opening rate"));
    if (!id || !(q > 0) || (rt > 0 && !all)) return;
    const m = inMatParts_(id),
      sg = rates_()[mk_(id)];
    open.push({
      row: r[0],
      mat: id,
      name: m.p,
      det: m.d,
      unit: m.u,
      q: q,
      rate: rt > 0 ? rt : "",
      sug: sg ? sg.rate : "",
      sugsrc: sg ? sg.src : "",
    });
  });
  return {
    rcv: all ? rcv.slice(0, 1500) : rcv,
    open: open,
    more: all && rcv.length > 1500,
    value: invValue_(),
  };
}

/** Inventory value now: On-hand x rate of every material. */
function invValue_() {
  const M = mat_(),
    g = ix_(M.T),
    R = rates_();
  let tot = 0,
    avg = 0,
    est = 0,
    n = 0,
    nv = 0;
  const miss = [];
  M.T.d.forEach((r) => {
    const id = String(g(r, "Material ID")).trim();
    if (!id) return;
    const s = stockOf_(id);
    if (!(s.onhand > 0)) return;
    n++;
    const x = R[mk_(id)];
    if (!x) {
      nv++;
      if (miss.length < 200) {
        const m = inMatParts_(id);
        miss.push({
          mat: id,
          name: m.p,
          det: m.d,
          unit: m.u,
          q: r2_(s.onhand),
        });
      }
      return;
    }
    const v = x.rate * s.onhand;
    tot += v;
    if (/^Average/.test(x.src)) avg += v;
    else est += v;
  });
  return {
    total: r2_(tot),
    avg: r2_(avg),
    est: r2_(est),
    items: n,
    unvalued: nv,
    miss: miss,
  };
}
function api_invValue(t) {
  inCan_(t);
  return invValue_();
}

/** Save rates. o = { rcv: [{row, rid, rate, inv?}], open: [{row, mat, rate}] }. A blank rate clears it (the PO rate is used again). */
function api_inRates_x_(t, o) {
  const s = inCan_(t);
  o = o || {};
  const rcv = (Array.isArray(o.rcv) ? o.rcv : []).slice(0, 1500),
    open = (Array.isArray(o.open) ? o.open : []).slice(0, 1500);
  if (!rcv.length && !open.length)
    throw new Error("Nothing to save - type a rate first.");
  const rateOf = (x, tag) => {
    if (blank_(x)) return "";
    const v = Number(String(x).replace(/,/g, "").trim());
    if (!isFinite(v) || v < 0)
      throw new Error(tag + "rate must be a number, 0 or more.");
    if (v > 1e8) throw new Error(tag + "rate looks too big.");
    return r2_(v);
  };
  rcv.forEach((x, i) => {
    x.r = rateOf(x.rate, "Receipt " + (x.rid || i + 1) + ": ");
    if (x.inv != null) x.inv = txt_(x.inv, 60);
  });
  open.forEach((x, i) => {
    x.r = rateOf(x.rate, (x.mat || "Opening line " + (i + 1)) + ": ");
  });
  return locked_(function () {
    const ss = SpreadsheetApp.getActive();
    let n1 = 0,
      n2 = 0;
    if (rcv.length) {
      const sh = ss.getSheetByName(SH.receipts.s);
      if (!sh) throw new Error("Missing sheet: " + SH.receipts.s);
      ensureCols_(sh, ["Rate"]);
      const hd = hdrs_(sh).map((x) => x.toLowerCase()),
        cR = hd.indexOf("rate") + 1,
        cI = hd.indexOf("receipt id") + 1,
        cV = hd.indexOf("invoice#") + 1,
        last = sh.getLastRow();
      rcv.forEach((x) => {
        const row = Number(x.row);
        if (!(row >= INV_CFG.firstDataRow) || row > last)
          throw new Error(
            "CHANGED: receipt " +
              (x.rid || row) +
              " is no longer there - reload the screen.",
          );
        if (
          cI &&
          x.rid &&
          String(sh.getRange(row, cI).getDisplayValue()).trim() !==
            String(x.rid).trim()
        )
          throw new Error(
            "CHANGED: receipt " +
              x.rid +
              " moved - reload the screen and try again.",
          );
        sh.getRange(row, cR).setValue(x.r);
        n1++;
        if (cV && x.inv != null && x.inv !== "")
          sh.getRange(row, cV).setValue(x.inv);
      });
    }
    if (open.length) {
      const sh = ss.getSheetByName(SH.opening.s);
      if (!sh) throw new Error("Missing sheet: " + SH.opening.s);
      ensureCols_(sh, ["Opening rate"]);
      const hd = hdrs_(sh).map((x) => x.toLowerCase()),
        cR = hd.indexOf("opening rate") + 1,
        cM = hd.indexOf("material id") + 1,
        last = sh.getLastRow();
      open.forEach((x) => {
        const row = Number(x.row);
        if (!(row >= INV_CFG.firstDataRow) || row > last)
          throw new Error(
            "CHANGED: the opening row of " +
              x.mat +
              " is no longer there - reload.",
          );
        if (
          cM &&
          x.mat &&
          mk_(sh.getRange(row, cM).getDisplayValue()) !== mk_(x.mat)
        )
          throw new Error(
            "CHANGED: the opening row of " +
              x.mat +
              " moved - reload and try again.",
          );
        sh.getRange(row, cR).setValue(x.r);
        n2++;
      });
    }
    bust_([].concat(n1 ? ["receipts"] : [], n2 ? ["opening"] : []));
    return { rcv: n1, open: n2, by: String(s.u), value: invValue_() };
  });
}
function api_inRates(t, o, rid) {
  return timed_(rid, () => api_inRates_x_(t, o));
}
