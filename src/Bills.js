/* Bills.gs - Purchase Bills (Accounts): vendor bills entered like a Tally purchase voucher.
   Same Apps Script project as Code.gs: all files share one global scope. Nothing here runs at load time.
   - One row per bill in the 'Purchase Bills' sheet; the item lines and the payments are kept as JSON in their own cells.
   - Line-wise GST: Qty x Rate - Disc % = Taxable; GST % on it -> CGST + SGST (same state) or IGST (other state).
   - A bill can be filled from the materials received (Receipts) of that vendor: the bill rate is then written back to the
     receipt (Rate + Invoice#), so the inventory value uses the real invoice rate.
   - Every number on the screens is worked out here from the stored lines (billCore_) - the sheet only stores what was typed. */

const BILL_HEAD = [
  "Voucher No",
  "Voucher Dt",
  "Bill No",
  "Bill Dt",
  "Vendor",
  "Vendor GSTIN",
  "Tax type",
  "JC PO#",
  "Receipt IDs",
  "Due date",
  "Items",
  "Taxable value",
  "CGST",
  "SGST",
  "IGST",
  "Total tax",
  "Round off",
  "Bill amount",
  "Amount on bill",
  "Paid amount",
  "Lines",
  "Payments",
  "Narration",
  "Files",
  "Entered by",
  "Entered on",
  "Updated by",
  "Updated on",
  "Part",
];
const BILL_PARTS = ["K", "P"]; // the billing part the purchase is booked in (like Client Accounts K / P); blank on old bills = P
const BILL_TAX = ["Intra-state", "Inter-state"]; // Intra = CGST + SGST, Inter = IGST
const BILL_GST = [0, 0.25, 3, 5, 12, 18, 28];
const BILL_MODES = [
  "Bank transfer",
  "Cheque",
  "UPI",
  "Cash",
  "Adjustment",
  "Other",
];
const BILL_GSTIN_RE = /^\d{2}[A-Z]{5}\d{4}[A-Z][1-9A-Z]Z[0-9A-Z]$/;
const BILL_STATES = {
  "01": "Jammu & Kashmir",
  "02": "Himachal Pradesh",
  "03": "Punjab",
  "04": "Chandigarh",
  "05": "Uttarakhand",
  "06": "Haryana",
  "07": "Delhi",
  "08": "Rajasthan",
  "09": "Uttar Pradesh",
  10: "Bihar",
  11: "Sikkim",
  12: "Arunachal Pradesh",
  13: "Nagaland",
  14: "Manipur",
  15: "Mizoram",
  16: "Tripura",
  17: "Meghalaya",
  18: "Assam",
  19: "West Bengal",
  20: "Jharkhand",
  21: "Odisha",
  22: "Chhattisgarh",
  23: "Madhya Pradesh",
  24: "Gujarat",
  26: "Dadra & Nagar Haveli and Daman & Diu",
  27: "Maharashtra",
  29: "Karnataka",
  30: "Goa",
  31: "Lakshadweep",
  32: "Kerala",
  33: "Tamil Nadu",
  34: "Puducherry",
  35: "Andaman & Nicobar",
  36: "Telangana",
  37: "Andhra Pradesh",
  38: "Ladakh",
  97: "Other territory",
};

/** The money of one bill. SAME code is in BillsUI.html (live form) - keep the two identical. */
function billCore_(lines, type, ro) {
  const N = (v) => {
      const x = Number(String(v == null ? "" : v).replace(/,/g, ""));
      return isFinite(x) ? x : 0;
    },
    R = (v) => Math.round(v * 100) / 100,
    inter = /^inter/i.test(String(type || ""));
  const L = (lines || []).map((l) => {
    const q = N(l.qty),
      rt = N(l.rate),
      dc = Math.min(100, Math.max(0, N(l.disc))),
      g = N(l.gst),
      tx = R(q * rt * (1 - dc / 100)),
      tax = R((tx * g) / 100),
      c = inter ? 0 : R(tax / 2);
    return {
      q: q,
      rt: rt,
      dc: dc,
      g: g,
      taxable: tx,
      cgst: c,
      sgst: inter ? 0 : R(tax - c),
      igst: inter ? tax : 0,
      tax: tax,
      total: R(tx + tax),
    };
  });
  const S = (k) => R(L.reduce((a, x) => a + x[k], 0)),
    taxable = S("taxable"),
    cgst = S("cgst"),
    sgst = S("sgst"),
    igst = S("igst"),
    tax = R(cgst + sgst + igst),
    gross = R(taxable + tax);
  const auto = R(Math.round(gross) - gross),
    rof = ro == null || String(ro).trim() === "" ? auto : R(N(ro)),
    rates = {};
  L.forEach((x) => {
    const o = (rates[x.g] = rates[x.g] || {
      g: x.g,
      taxable: 0,
      cgst: 0,
      sgst: 0,
      igst: 0,
    });
    o.taxable = R(o.taxable + x.taxable);
    o.cgst = R(o.cgst + x.cgst);
    o.sgst = R(o.sgst + x.sgst);
    o.igst = R(o.igst + x.igst);
  });
  return {
    lines: L,
    taxable: taxable,
    cgst: cgst,
    sgst: sgst,
    igst: igst,
    tax: tax,
    gross: gross,
    auto: auto,
    ro: rof,
    total: R(gross + rof),
    inter: inter,
    rates: Object.keys(rates)
      .map((k) => rates[k])
      .sort((a, b) => a.g - b.g),
  };
}

function billSheet_() {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName(SH.bills.s);
  if (!sh) {
    sh = ss.insertSheet(SH.bills.s);
    sh.getRange(1, 1, 1, BILL_HEAD.length).setValues([
      BILL_HEAD.map(
        () =>
          "Purchase Bills - vendor bills entered in the web app (Accounts > Purchase Bills). Lines and Payments are kept as data - edit them in the app.",
      ),
    ]);
    sh.getRange(INV_CFG.headerRow, 1, 1, BILL_HEAD.length)
      .setValues([BILL_HEAD])
      .setFontWeight("bold");
    sh.setFrozenRows(INV_CFG.headerRow);
    HDR_ = {};
  }
  ensureCols_(sh, BILL_HEAD);
  return sh;
}
function bJson_(v, def) {
  try {
    const o = JSON.parse(String(v || ""));
    return o == null ? def : o;
  } catch (e) {
    return def;
  }
}
function billNoKey_(v) {
  return String(v || "")
    .toUpperCase()
    .replace(/[^A-Z0-9]/g, "");
}
function billOurGst_() {
  return String(
    PropertiesService.getScriptProperties().getProperty("bill_our_gstin") || "",
  )
    .trim()
    .toUpperCase();
}
function billDays_(s) {
  const m = String(s || "").match(/(\d{1,3})/);
  return m ? Number(m[1]) : null;
}

/* ---------- one pass over the bills: every bill with its sums, paid, balance and status ---------- */
function billIdx_() {
  if (MEMO_.billIdx) return MEMO_.billIdx;
  const T = raw_("bills"),
    g = ix_(T),
    tk = todayKey_(),
    list = [],
    rids = {};
  T.d.forEach((r) => {
    const id = String(g(r, "Voucher No")).trim();
    if (!id) return;
    const lines = bJson_(g(r, "Lines"), []),
      pays = bJson_(g(r, "Payments"), []),
      c = billCore_(lines, g(r, "Tax type"), g(r, "Round off"));
    const paid = r2_(pays.reduce((a, p) => a + nv_(p.amt), 0)),
      bal = r2_(c.total - paid),
      due = String(g(r, "Due date")).trim(),
      dk = dk_(due);
    const over = bal > 0.5 && dk && dk < tk ? sDays_(dk, tk) : 0;
    const st =
      bal <= 0.5
        ? "Paid"
        : over > 0
          ? "Overdue"
          : paid > 0.5
            ? "Part paid"
            : "Unpaid";
    const o = {
      row: r[0],
      id: id,
      vdt: String(g(r, "Voucher Dt")),
      no: String(g(r, "Bill No")),
      dt: String(g(r, "Bill Dt")),
      vendor: String(g(r, "Vendor")).trim(),
      gstin: String(g(r, "Vendor GSTIN")).trim(),
      type: String(g(r, "Tax type")).trim() || "Intra-state",
      part: billPart_(g(r, "Part")),
      jc: String(g(r, "JC PO#")).trim(),
      rids: String(g(r, "Receipt IDs"))
        .split(/[,\s]+/)
        .filter(Boolean),
      due: due,
      lines: lines,
      pays: pays,
      onBill: String(g(r, "Amount on bill")).trim(),
      narr: String(g(r, "Narration")),
      files: bJson_(g(r, "Files"), []),
      by: String(g(r, "Entered by")),
      on: String(g(r, "Entered on")),
      upBy: String(g(r, "Updated by")),
      upOn: String(g(r, "Updated on")),
      c: c,
      paid: paid,
      bal: bal,
      over: over,
      status: st,
    };
    o.rids.forEach((x) => (rids[mk_(x)] = o.id));
    list.push(o);
  });
  return (MEMO_.billIdx = { list: list, rids: rids });
}
function billPart_(v) {
  const x = String(v || "")
    .trim()
    .toUpperCase();
  return BILL_PARTS.indexOf(x) >= 0 ? x : "P";
}
function sDays_(k1, k2) {
  const d = (k) =>
    Date.UTC(Math.floor(k / 10000), (Math.floor(k / 100) % 100) - 1, k % 100) /
    864e5;
  return Math.round(d(k2) - d(k1));
}

/** The Purchase Bills screen. */
function billsView_() {
  const h = [
    "Voucher No",
    "Bill Dt",
    "Bill No",
    "Part",
    "Vendor",
    "Vendor GSTIN",
    "Tax type",
    "Items",
    "Taxable value",
    "CGST",
    "SGST",
    "IGST",
    "Bill amount",
    "Paid",
    "Balance",
    "Due date",
    "Overdue days",
    "Status",
    "JC PO#",
    "Receipt IDs",
    "Bill copy",
    "Narration",
    "Voucher Dt",
    "Entered by",
  ];
  const d = billIdx_().list.map((b) => [
    b.row,
    b.id,
    b.dt,
    b.no,
    b.part,
    b.vendor,
    b.gstin,
    b.type === "Inter-state"
      ? "Inter-state (IGST)"
      : "Intra-state (CGST + SGST)",
    NUM_(b.lines.length),
    NUM_(b.c.taxable),
    NUM_(b.c.cgst),
    NUM_(b.c.sgst),
    NUM_(b.c.igst),
    NUM_(b.c.total),
    NUM_(b.paid),
    NUM_(b.bal),
    b.due,
    b.over ? NUM_(b.over) : "",
    b.status,
    b.jc,
    b.rids.join(", "),
    b.files.length ? NUM_(b.files.length) : "",
    b.narr,
    b.vdt,
    b.by,
  ]);
  d.sort((a, b) => (dk_(b[2]) || 0) - (dk_(a[2]) || 0) || b[0] - a[0]);
  return { h: h, d: d };
}

/* ---------- who may do what ---------- */
function billCan_(t) {
  const s = ses_(t);
  if (!can_(s, "bills"))
    throw new Error("You do not have access to Purchase Bills.");
  return s;
}

/** Everything the bill form needs: vendors (with GSTIN + credit days), our GSTIN, what each material was billed with last time. */
function api_billLists(t) {
  const s = billCan_(t),
    V = raw_("vendors"),
    gv = ix_(V),
    vend = {};
  V.d.forEach((r) => {
    const n = String(gv(r, "Vendor Name")).trim();
    if (!n || lc_(gv(r, "Active")) === "no") return;
    vend[lc_(n)] = {
      n: n,
      gst: String(gv(r, "GST No.")).trim().toUpperCase(),
      days: billDays_(gv(r, "Payment terms")),
    };
  });
  const X = billIdx_(),
    mats = {},
    items = {};
  X.list
    .slice()
    .sort((a, b) => (dk_(a.dt) || 0) - (dk_(b.dt) || 0))
    .forEach((b) => {
      if (b.vendor && !vend[lc_(b.vendor)])
        vend[lc_(b.vendor)] = { n: b.vendor, gst: b.gstin, days: null, old: 1 };
      else if (b.vendor && !vend[lc_(b.vendor)].gst && b.gstin)
        vend[lc_(b.vendor)].gst = b.gstin;
      b.lines.forEach((l) => {
        if (l.mat)
          mats[mk_(l.mat)] = {
            hsn: l.hsn || "",
            gst: l.gst,
            rate: l.rate,
            unit: l.unit || "",
          };
        else if (l.item)
          items[lc_(l.item)] = {
            n: l.item,
            hsn: l.hsn || "",
            gst: l.gst,
            unit: l.unit || "",
          };
      });
    });
  const jcs = {};
  (typeof po_ === "function" ? po_() : []).forEach((o) => {
    if (o.jc && !jcs[lc_(o.jc)])
      jcs[lc_(o.jc)] = {
        jc: String(o.jc).trim(),
        v: String(o.vendor || "").trim(),
      };
  });
  return {
    vendors: Object.keys(vend)
      .map((k) => vend[k])
      .sort((a, b) => a.n.localeCompare(b.n)),
    our: billOurGst_(),
    cfg: billCfg_(),
    states: BILL_STATES,
    gst: BILL_GST,
    modes: BILL_MODES,
    mats: mats,
    items: Object.keys(items).map((k) => items[k]),
    jcs: Object.keys(jcs).map((k) => jcs[k]),
    canEdit: canX_(s, "bills", "edit"),
    canPay: canX_(s, "bills", "pay"),
    canTerms: canX_(s, "bills", "terms"),
    admin: s.m.indexOf("Admin") >= 0,
    me: String(s.u),
  };
}
/** One bill for the form / the bill view. */
function api_billGet(t, row) {
  billCan_(t);
  const b = billIdx_().list.find((x) => x.row === Number(row));
  if (!b) throw new Error("CHANGED: this bill is no longer there - reload.");
  return {
    row: b.row,
    id: b.id,
    part: b.part,
    vdt: b.vdt,
    no: b.no,
    dt: b.dt,
    vendor: b.vendor,
    gstin: b.gstin,
    type: b.type,
    jc: b.jc,
    due: b.due,
    lines: b.lines,
    pays: b.pays,
    onBill: b.onBill,
    narr: b.narr,
    files: b.files,
    by: b.by,
    on: b.on,
    upBy: b.upBy,
    upOn: b.upOn,
    ro: b.c.ro,
    auto: b.c.auto,
    c: b.c,
    paid: b.paid,
    bal: b.bal,
    status: b.status,
    over: b.over,
  };
}
/** Materials received from this vendor (or on this JC PO#) that are not on a bill yet - to fill the bill lines. */
function api_billRcv(t, vendor, jc, row) {
  billCan_(t);
  const T = raw_("receipts"),
    g = ix_(T),
    pv = typeof inPoVendor_ === "function" ? inPoVendor_() : {},
    X = billIdx_(),
    mine = (X.list.find((b) => b.row === Number(row)) || { rids: [] }).rids.map(
      mk_,
    );
  const lv = lc_(vendor),
    lj = lc_(jc),
    out = [];
  T.d.forEach((r) => {
    const rid = String(g(r, "Receipt ID")).trim(),
      id = String(g(r, "Material ID")).trim();
    if (!rid || !id) return;
    if (X.rids[mk_(rid)] && mine.indexOf(mk_(rid)) < 0) return; // already on another bill
    const j = String(g(r, "JC PO#")).trim(),
      v = String(g(r, "Vendor")).trim() || pv[lc_(j)] || "";
    if (lj ? lc_(j) !== lj : lc_(v) !== lv) return;
    const m =
        typeof inMatParts_ === "function"
          ? inMatParts_(id)
          : { p: "", d: "", u: "" },
      rr = rcvRowRate_(g, r);
    out.push({
      rid: rid,
      dt: String(g(r, "Receipt Dt")),
      inv: String(g(r, "Invoice#")).trim(),
      jc: j,
      vendor: v,
      mat: id,
      name: m.p,
      det: m.d,
      unit: m.u,
      q: nv_(g(r, "Recd Qty")),
      rate: rr ? rr.rate : "",
      src: rr ? rr.src : "",
    });
  });
  out.sort((a, b) => (dk_(b.dt) || 0) - (dk_(a.dt) || 0));
  return out.slice(0, 400);
}

/* ---------- save a bill (new or edit) ---------- */
function api_billSave(t, row, o, rid) {
  return timed_(rid, () => api_billSave_x_(t, row, o));
}
function api_billSave_x_(t, row, o) {
  const s = billCan_(t);
  o = o || {};
  if (!row) needNE_(t, "bills", false); // a saved bill: edit rule below (own bill the same day, or the Edit tick)
  const vendor = txt_(o.vendor, 120).trim(),
    no = txt_(o.no, 40).trim(),
    gstin = String(o.gstin || "")
      .trim()
      .toUpperCase()
      .replace(/\s/g, "");
  if (!vendor) throw new Error("Vendor is required.");
  if (!no)
    throw new Error("Bill No (the vendor's invoice number) is required.");
  const dt = date_(o.dt);
  if (!dt) throw new Error("Bill Dt is required.");
  if (dk_(dt) > todayKey_())
    throw new Error("Bill Dt cannot be in the future.");
  const vdt = o.vdt ? date_(o.vdt) : today_(),
    due = o.due ? date_(o.due) : null;
  if (due && dk_(due) < dk_(dt))
    throw new Error("Due date is before the bill date.");
  if (gstin && !BILL_GSTIN_RE.test(gstin))
    throw new Error(
      "Vendor GSTIN " +
        gstin +
        " is not valid (15 characters, e.g. 06ABCDE1234F1Z5).",
    );
  const part = String(o.part || "")
    .trim()
    .toUpperCase();
  if (BILL_PARTS.indexOf(part) < 0)
    throw new Error("Choose the part of this purchase: K or P.");
  const type =
    BILL_TAX.find((x) => lc_(x) === lc_(String(o.type || "").split(" ")[0])) ||
    "Intra-state";
  const L = (Array.isArray(o.lines) ? o.lines : [])
    .slice(0, 200)
    .map((l, i) => {
      const n = "Line " + (i + 1) + ": ",
        q = num_(
          String(l.qty == null ? "" : l.qty).replace(/,/g, "") || 0,
          n + "Qty",
        ),
        rt = num_(
          String(l.rate == null ? "" : l.rate).replace(/,/g, "") || 0,
          n + "Rate",
        );
      const dc = num_(String(l.disc == null ? "" : l.disc) || 0, n + "Disc %"),
        gs = num_(String(l.gst == null ? "" : l.gst) || 0, n + "GST %");
      return {
        mat: String(l.mat || "").trim(),
        item: txt_(l.item, 160).trim(),
        hsn: String(l.hsn || "")
          .replace(/[^0-9A-Za-z]/g, "")
          .slice(0, 10),
        qty: q,
        unit: txt_(l.unit, 20).trim(),
        rate: rt,
        disc: dc,
        gst: gs,
        rid: String(l.rid || "").trim(),
      };
    })
    .filter((l) => l.mat || l.item || l.qty || l.rate);
  if (!L.length) throw new Error("Add at least one item line.");
  L.forEach((l, i) => {
    const n = "Line " + (i + 1) + ": ";
    if (!l.item && !l.mat) throw new Error(n + "item name is required.");
    if (!(l.qty > 0)) throw new Error(n + "Qty must be more than 0.");
    if (l.rate < 0) throw new Error(n + "Rate cannot be minus.");
    if (l.disc < 0 || l.disc > 100)
      throw new Error(n + "Disc % must be 0 to 100.");
    if (BILL_GST.indexOf(l.gst) < 0)
      throw new Error(n + "GST % must be one of " + BILL_GST.join(", ") + ".");
    if (l.mat) {
      const M = mat_(),
        mr = M.map.get(mk_(l.mat));
      if (!mr)
        throw new Error(n + "material " + l.mat + " is not in Materials.");
      l.mat = String(ix_(M.T)(mr, "Material ID")).trim() || l.mat;
    }
    if (l.hsn && !/^\d{4,8}$/.test(l.hsn))
      throw new Error(n + "HSN / SAC " + l.hsn + " must be 4 to 8 digits.");
  });
  const c = billCore_(L, type, o.ro);
  if (!(c.taxable > 0)) throw new Error("Bill value must be more than 0.");
  if (Math.abs(c.ro) > 100)
    throw new Error(
      "Round off looks too big (" + c.ro + ") - check the lines.",
    );
  const onBill = blank_(o.onBill)
    ? ""
    : r2_(num_(String(o.onBill).replace(/,/g, ""), "Amount on bill"));
  if (onBill !== "" && Math.abs(onBill - c.total) > 1 && !o.force)
    throw new Error(
      "MISMATCH: the bill says " +
        onBill +
        " but the lines add up to " +
        c.total +
        ". Check the lines, or save anyway.",
    );
  return locked_(function () {
    const sh = billSheet_(),
      X = billIdx_(),
      old = row ? X.list.find((b) => b.row === Number(row)) : null;
    if (row && !old)
      throw new Error("CHANGED: this bill is no longer there - reload.");
    if (
      old &&
      !canX_(s, "bills", "edit") &&
      !(lc_(old.by) === lc_(s.u) && dk_(old.on) === todayKey_())
    )
      throw new Error(
        "You can only correct your own bill on the day you entered it. Ask the admin to tick Purchase Bills > edit.",
      );
    const dup = X.list.find(
      (b) =>
        b !== old &&
        lc_(b.vendor) === lc_(vendor) &&
        billNoKey_(b.no) === billNoKey_(no),
    );
    if (dup)
      throw new Error(
        "Bill No " +
          no +
          " of " +
          vendor +
          " is already entered as " +
          dup.id +
          " (" +
          dup.dt +
          ").",
      );
    /* receipts on this bill: each one once, and not on another bill */
    const R = raw_("receipts"),
      gr = ix_(R),
      byRid = {};
    R.d.forEach((r) => {
      const k = mk_(gr(r, "Receipt ID"));
      if (k) byRid[k] = r;
    });
    const used = {};
    L.forEach((l, i) => {
      if (!l.rid) return;
      const k = mk_(l.rid),
        r = byRid[k];
      if (!r)
        throw new Error(
          "Line " + (i + 1) + ": receipt " + l.rid + " was not found.",
        );
      if (used[k]) throw new Error("Receipt " + l.rid + " is on two lines.");
      used[k] = 1;
      if (X.rids[k] && (!old || X.rids[k] !== old.id))
        throw new Error(
          "Receipt " + l.rid + " is already on bill " + X.rids[k] + ".",
        );
      if (l.mat && mk_(gr(r, "Material ID")) !== mk_(l.mat))
        throw new Error(
          "Line " +
            (i + 1) +
            ": receipt " +
            l.rid +
            " is for " +
            gr(r, "Material ID") +
            ", not " +
            l.mat +
            ".",
        );
      l.rid = String(gr(r, "Receipt ID")).trim();
    });
    const now = Utilities.formatDate(
        new Date(),
        sheetTz_(),
        "dd-MMM-yyyy HH:mm",
      ),
      id = old ? old.id : nextIds_("bills", 1)[0];
    const lines = L.map((l) => {
      const x = { item: l.item, qty: l.qty, rate: l.rate, gst: l.gst };
      if (l.mat) x.mat = l.mat;
      if (l.hsn) x.hsn = l.hsn;
      if (l.unit) x.unit = l.unit;
      if (l.disc) x.disc = l.disc;
      if (l.rid) x.rid = l.rid;
      return x;
    });
    const files = Array.isArray(o.files)
      ? o.files
          .filter((f) => f && f.id)
          .slice(0, 10)
          .map((f) => ({
            id: String(f.id).slice(0, 80),
            name: String(f.name || "bill").slice(0, 120),
            mime: String(f.mime || "").slice(0, 60),
            dt: String(f.dt || "").slice(0, 20),
            by: String(f.by || s.u).slice(0, 60),
          }))
      : old
        ? old.files
        : [];
    const rids = Object.keys(used).map((k) =>
      String(gr(byRid[k], "Receipt ID")).trim(),
    );
    const v = {
      "Voucher No": id,
      "Voucher Dt": old && !o.vdt ? date_(fmtIso_(old.vdt)) : vdt,
      "Bill No": no,
      Part: part,
      "Bill Dt": dt,
      Vendor: vendor,
      "Vendor GSTIN": gstin,
      "Tax type": type,
      "JC PO#": txt_(o.jc, 40).trim(),
      "Receipt IDs": rids.join(", "),
      "Due date": due || "",
      Items: lines.length,
      "Taxable value": c.taxable,
      CGST: c.cgst,
      SGST: c.sgst,
      IGST: c.igst,
      "Total tax": c.tax,
      "Round off": c.ro,
      "Bill amount": c.total,
      "Amount on bill": onBill,
      "Paid amount": old ? old.paid : 0,
      Lines: JSON.stringify(lines),
      Payments: JSON.stringify(old ? old.pays : []),
      Narration: txt_(o.narr, 500),
      Files: JSON.stringify(files),
    };
    if (old) {
      v["Updated by"] = String(s.u);
      v["Updated on"] = now;
    } else {
      v["Entered by"] = String(s.u);
      v["Entered on"] = now;
    }
    if (old && c.total < old.paid - 0.5)
      throw new Error(
        "Already paid " +
          old.paid +
          " on this bill - the bill cannot be less than that.",
      );
    const r = old ? old.row : nextEmptyRow_(sh, SH.bills.k);
    fastWrite_(sh, r, v);
    /* the bill is the final word on the rate: write it (and the invoice number) to each receipt on the bill */
    let nr = 0;
    if (rids.length) {
      const rs = SpreadsheetApp.getActive().getSheetByName(SH.receipts.s);
      ensureCols_(rs, ["Rate", "Invoice#"]);
      const hd = hdrs_(rs).map((x) => x.toLowerCase()),
        cR = hd.indexOf("rate") + 1,
        cI = hd.indexOf("invoice#") + 1;
      L.forEach((l) => {
        if (!l.rid) return;
        const r0 = byRid[mk_(l.rid)],
          rate = r2_(l.rate * (1 - (l.disc || 0) / 100));
        if (cR && Math.abs(nv_(gr(r0, "Rate")) - rate) > 0.004) {
          rs.getRange(r0[0], cR).setValue(rate);
          nr++;
        }
        if (cI && blank_(gr(r0, "Invoice#")))
          rs.getRange(r0[0], cI).setValue(no);
      });
    }
    bust_(["bills"].concat(rids.length ? ["receipts"] : []));
    return { id: id, row: r, total: c.total, rates: nr };
  });
}
function fmtIso_(d) {
  const k = dk_(d);
  return k
    ? String(k).slice(0, 4) +
        "-" +
        String(k).slice(4, 6) +
        "-" +
        String(k).slice(6, 8)
    : "";
}

/* ---------- payments made to the vendor against a bill ---------- */
function api_billPay(t, row, p, rid) {
  return timed_(rid, () => {
    const s = billCan_(t);
    if (!canX_(s, "bills", "pay"))
      throw new Error(
        "You cannot record bill payments. Ask the admin to tick Purchase Bills > pay.",
      );
    p = p || {};
    const del = p.del != null;
    return locked_(function () {
      const X = billIdx_(),
        b = X.list.find((x) => x.row === Number(row));
      if (!b)
        throw new Error("CHANGED: this bill is no longer there - reload.");
      const pays = b.pays.slice();
      if (del) {
        const i = Number(p.del);
        if (!pays[i])
          throw new Error("CHANGED: that payment is no longer there - reload.");
        pays.splice(i, 1);
      } else {
        const dt = date_(p.dt);
        if (!dt) throw new Error("Payment date is required.");
        if (dk_(dt) > todayKey_())
          throw new Error("Payment date cannot be in the future.");
        const amt = r2_(num_(String(p.amt || "").replace(/,/g, ""), "Amount"));
        if (!(amt > 0)) throw new Error("Amount must be more than 0.");
        if (amt > b.bal + 0.5)
          throw new Error("Only " + b.bal + " is left to pay on " + b.id + ".");
        const mode = BILL_MODES.find((x) => lc_(x) === lc_(p.mode)) || "Other";
        pays.push({
          dt: fmtDate_(dt),
          amt: amt,
          mode: mode,
          ref: txt_(p.ref, 80).trim(),
          tds: blank_(p.tds) ? 0 : r2_(num_(p.tds, "TDS")),
          by: String(s.u),
          on: Utilities.formatDate(new Date(), sheetTz_(), "dd-MMM-yyyy HH:mm"),
        });
      }
      const sh = billSheet_(),
        paid = r2_(pays.reduce((a, x) => a + nv_(x.amt), 0));
      fastWrite_(sh, b.row, {
        Payments: JSON.stringify(pays),
        "Paid amount": paid,
      });
      bust_(["bills"]);
      return { id: b.id, paid: paid, bal: r2_(b.c.total - paid) };
    });
  });
}

/** One payment to a vendor that clears several of their bills (e.g. one bank transfer for 5 bills).
 *  p = { vendor, dt, mode, ref, note, lines: [{ row, amt }] }. All bills are checked first, then all are written in the same lock. */
function api_billPayMany(t, p, rid) {
  return timed_(rid, () => {
    const s = billCan_(t);
    if (!canX_(s, "bills", "pay"))
      throw new Error(
        "You cannot record bill payments. Ask the admin to tick Purchase Bills > pay.",
      );
    p = p || {};
    const dt = date_(p.dt);
    if (!dt) throw new Error("Payment date is required.");
    if (dk_(dt) > todayKey_())
      throw new Error("Payment date cannot be in the future.");
    const mode = BILL_MODES.find((x) => lc_(x) === lc_(p.mode)) || "Other",
      lines = (Array.isArray(p.lines) ? p.lines : []).filter(
        (l) => l && Number(String(l.amt).replace(/,/g, "")) > 0,
      );
    if (!lines.length)
      throw new Error(
        "Tick at least one bill and enter the amount paid on it.",
      );
    if (lines.length > 200) throw new Error("Pay at most 200 bills in one go.");
    return locked_(function () {
      const X = billIdx_(),
        ven = lc_(p.vendor),
        on = Utilities.formatDate(new Date(), sheetTz_(), "dd-MMM-yyyy HH:mm"),
        sh = billSheet_(),
        seen = {};
      const todo = lines.map((l) => {
        const b = X.list.find((x) => x.row === Number(l.row));
        if (!b) throw new Error("CHANGED: a bill is no longer there - reload.");
        if (seen[b.row]) throw new Error(b.id + " is ticked twice.");
        seen[b.row] = 1;
        if (ven && lc_(b.vendor) !== ven)
          throw new Error(
            b.id + " is a bill of " + b.vendor + ", not " + p.vendor + ".",
          );
        const amt = r2_(num_(String(l.amt).replace(/,/g, ""), "Amount"));
        if (amt > b.bal + 0.5)
          throw new Error(
            "Only " +
              b.bal +
              " is left to pay on " +
              b.id +
              " (you entered " +
              amt +
              ").",
          );
        return { b: b, amt: amt };
      });
      const tot = r2_(todo.reduce((a, x) => a + x.amt, 0)),
        ref = txt_(p.ref, 80).trim(),
        note =
          todo.length > 1
            ? "One payment of " + tot + " for " + todo.length + " bills"
            : "";
      const out = todo.map((x) => {
        const pays = x.b.pays.slice();
        pays.push({
          dt: fmtDate_(dt),
          amt: x.amt,
          mode: mode,
          ref: ref,
          tds: 0,
          by: String(s.u),
          on: on,
          note: txt_(p.note || note, 200),
        });
        const paid = r2_(pays.reduce((a, y) => a + nv_(y.amt), 0));
        fastWrite_(sh, x.b.row, {
          Payments: JSON.stringify(pays),
          "Paid amount": paid,
        });
        return { id: x.b.id, amt: x.amt, bal: r2_(x.b.c.total - paid) };
      });
      bust_(["bills"]);
      return { total: tot, bills: out };
    });
  });
}

/* ---------- bill copy (photo / PDF) - JaroiFiles store, 'Bill Copies' folder ---------- */
function api_billFileAdd(t, f, rid) {
  return timed_(rid, () => {
    const s = billCan_(t);
    f = f || {};
    if (typeof jfSave !== "function")
      throw new Error(
        "JaroiFiles.gs is not in this Apps Script project - add it from the Task Manager (Users > File access).",
      );
    const mime = String(f.mime || ""),
      name = String(f.name || "bill")
        .replace(/[\\/:*?"<>|]/g, "_")
        .trim()
        .slice(0, 120),
      b64 = String(f.data || "");
    if (!/^image\/(jpeg|png)$|^application\/pdf$/.test(mime))
      throw new Error("Add a photo (JPG / PNG) or a PDF of the bill.");
    if (b64.length * 0.75 > 8 * 1024 * 1024)
      throw new Error(name + " is too large (max 8 MB).");
    const r = jfSave(
      "Bill Copies",
      Utilities.newBlob(Utilities.base64Decode(b64), mime, name),
      s.u,
    );
    CacheService.getScriptCache().put("bfile_" + r.id, s.u, 21600);
    return {
      id: r.id,
      name: r.name,
      mime: mime,
      dt: fmtIso_(today_()),
      by: String(s.u),
    };
  });
}
function api_billFileGet(t, id) {
  const s = billCan_(t);
  id = String(id || "");
  const ok =
    !!CacheService.getScriptCache().get("bfile_" + id) ||
    billIdx_().list.some((b) => b.files.some((f) => f.id === id));
  if (!ok) throw new Error("This file is not on any bill.");
  if (typeof jfGet !== "function")
    throw new Error("JaroiFiles.gs is not in this Apps Script project.");
  return jfGet(id, s.u);
}
/** Admin settings of the bill form: mode 'simple' = only the bill total (no item lines), 'items' = item lines like Tally;
   jc = show the JC PO# box. Default: simple, no JC PO#. */
function billCfg_() {
  const o = bJson_(
    PropertiesService.getScriptProperties().getProperty("bill_cfg"),
    {},
  );
  return { mode: o.mode === "items" ? "items" : "simple", jc: !!o.jc };
}
/** Admin: our own GSTIN (decides CGST + SGST or IGST from the vendor's GSTIN) and the bill form settings. */
function api_billSet(t, o) {
  admin_(t);
  o = o || {};
  const P = PropertiesService.getScriptProperties(),
    g = String(o.our || "")
      .trim()
      .toUpperCase();
  if (g && !BILL_GSTIN_RE.test(g))
    throw new Error(g + " is not a valid GSTIN.");
  P.setProperty("bill_our_gstin", g);
  const cfg = { mode: o.mode === "items" ? "items" : "simple", jc: !!o.jc };
  P.setProperty("bill_cfg", JSON.stringify(cfg));
  return { our: g, cfg: cfg };
}

/* ---------- reports: vendor ledger, GST (input tax) by month and rate, HSN summary, item-wise purchases ---------- */
function api_billReport(t, from, to) {
  billCan_(t);
  const f = from ? dk_(date_(from)) : 0,
    e = to ? dk_(date_(to)) : 99999999,
    tk = todayKey_(),
    X = billIdx_();
  const B = X.list.filter((b) => {
    const k = dk_(b.dt) || 0;
    return k >= f && k <= e;
  });
  const V = {},
    M = {},
    H = {},
    I = {},
    KP = {},
    R = r2_;
  B.forEach((b) => {
    const v = (V[lc_(b.vendor)] = V[lc_(b.vendor)] || {
      vendor: b.vendor,
      gstin: b.gstin,
      n: 0,
      k: 0,
      p: 0,
      taxable: 0,
      tax: 0,
      total: 0,
      paid: 0,
      bal: 0,
      over: 0,
      b0: 0,
      b30: 0,
      b60: 0,
      b90: 0,
      last: "",
    });
    if (b.part === "K") v.k = R(v.k + b.c.total);
    else v.p = R(v.p + b.c.total);
    const km = String(dk_(b.dt) || "").slice(0, 6),
      kp = (KP[km] = KP[km] || {
        m: km,
        kn: 0,
        k: 0,
        kt: 0,
        pn: 0,
        p: 0,
        pt: 0,
        ptax: 0,
      });
    if (b.part === "K") {
      kp.kn++;
      kp.k = R(kp.k + b.c.total);
      kp.kt = R(kp.kt + b.c.taxable);
    } else {
      kp.pn++;
      kp.p = R(kp.p + b.c.total);
      kp.pt = R(kp.pt + b.c.taxable);
      kp.ptax = R(kp.ptax + b.c.tax);
    }
    v.n++;
    v.taxable = R(v.taxable + b.c.taxable);
    v.tax = R(v.tax + b.c.tax);
    v.total = R(v.total + b.c.total);
    v.paid = R(v.paid + b.paid);
    v.bal = R(v.bal + b.bal);
    if (!v.gstin) v.gstin = b.gstin;
    if (b.status === "Overdue") v.over = R(v.over + b.bal);
    if (b.bal > 0.5) {
      const age = sDays_(dk_(b.dt) || tk, tk);
      if (age <= 30) v.b0 = R(v.b0 + b.bal);
      else if (age <= 60) v.b30 = R(v.b30 + b.bal);
      else if (age <= 90) v.b60 = R(v.b60 + b.bal);
      else v.b90 = R(v.b90 + b.bal);
    }
    if ((dk_(b.dt) || 0) > (dk_(v.last) || 0)) v.last = b.dt;
    const mk = String(dk_(b.dt) || "").slice(0, 6);
    b.c.rates.forEach((x) => {
      const k = mk + "|" + x.g,
        o = (M[k] = M[k] || {
          m: mk,
          g: x.g,
          n: 0,
          taxable: 0,
          cgst: 0,
          sgst: 0,
          igst: 0,
        });
      o.n++;
      o.taxable = R(o.taxable + x.taxable);
      o.cgst = R(o.cgst + x.cgst);
      o.sgst = R(o.sgst + x.sgst);
      o.igst = R(o.igst + x.igst);
    });
    b.lines.forEach((l, i) => {
      const c = b.c.lines[i];
      if (!c) return;
      const hk = (l.hsn || "(no HSN)") + "|" + c.g,
        h = (H[hk] = H[hk] || {
          hsn: l.hsn || "(no HSN)",
          g: c.g,
          q: 0,
          taxable: 0,
          tax: 0,
        });
      h.q = R(h.q + c.q);
      h.taxable = R(h.taxable + c.taxable);
      h.tax = R(h.tax + c.tax);
      const ik = l.mat ? "m:" + mk_(l.mat) : "i:" + lc_(l.item),
        it = (I[ik] = I[ik] || {
          mat: l.mat || "",
          item: l.item || "",
          unit: l.unit || "",
          q: 0,
          taxable: 0,
          n: 0,
          min: null,
          max: null,
          vendors: {},
        });
      it.q = R(it.q + c.q);
      it.taxable = R(it.taxable + c.taxable);
      it.n++;
      const rr = c.q ? c.taxable / c.q : 0;
      it.min = it.min == null ? rr : Math.min(it.min, rr);
      it.max = it.max == null ? rr : Math.max(it.max, rr);
      it.vendors[b.vendor] = 1;
    });
  });
  const mn = (k) => {
    const y = String(k).slice(0, 4),
      m = Number(String(k).slice(4, 6));
    return (
      [
        "Jan",
        "Feb",
        "Mar",
        "Apr",
        "May",
        "Jun",
        "Jul",
        "Aug",
        "Sep",
        "Oct",
        "Nov",
        "Dec",
      ][m - 1] +
      "-" +
      y
    );
  };
  const vend = Object.keys(V)
    .map((k) => V[k])
    .sort((a, b) => b.bal - a.bal || b.total - a.total);
  const gst = Object.keys(M)
    .map((k) => M[k])
    .sort((a, b) => a.m.localeCompare(b.m) || a.g - b.g)
    .map((x) =>
      Object.assign(x, { mon: mn(x.m), tax: R(x.cgst + x.sgst + x.igst) }),
    );
  const hsn = Object.keys(H)
    .map((k) => H[k])
    .sort((a, b) => b.taxable - a.taxable);
  const items = Object.keys(I)
    .map((k) => {
      const x = I[k],
        m =
          x.mat && typeof inMatParts_ === "function"
            ? inMatParts_(x.mat)
            : null;
      return {
        mat: x.mat,
        item: x.item || (m ? m.p : ""),
        det: m ? m.d : "",
        unit: x.unit || (m ? m.u : ""),
        q: x.q,
        taxable: x.taxable,
        avg: x.q ? R(x.taxable / x.q) : 0,
        min: R(x.min || 0),
        max: R(x.max || 0),
        n: x.n,
        vendors: Object.keys(x.vendors).join(", "),
      };
    })
    .sort((a, b) => b.taxable - a.taxable);
  const S = (k) => R(B.reduce((a, b) => a + b.c[k], 0)),
    SP = (pt) => R(B.reduce((a, b) => a + (b.part === pt ? b.c.total : 0), 0));
  const kp = Object.keys(KP)
    .sort()
    .map((k) => {
      const x = KP[k],
        t = x.k + x.p;
      return Object.assign(x, {
        mon: mn(k),
        tot: R(t),
        kpc: t ? Math.round((x.k / t) * 1000) / 10 : 0,
        ppc: t ? Math.round((x.p / t) * 1000) / 10 : 0,
      });
    });
  return {
    from: from || "",
    to: to || "",
    n: B.length,
    tot: {
      taxable: S("taxable"),
      cgst: S("cgst"),
      sgst: S("sgst"),
      igst: S("igst"),
      tax: S("tax"),
      total: S("total"),
      k: SP("K"),
      p: SP("P"),
      kn: B.filter((b) => b.part === "K").length,
      pn: B.filter((b) => b.part === "P").length,
      paid: R(B.reduce((a, b) => a + b.paid, 0)),
      bal: R(B.reduce((a, b) => a + b.bal, 0)),
    },
    vendors: vend,
    kp: kp,
    gst: gst,
    hsn: hsn,
    items: items.slice(0, 1500),
  };
}

/* ---------- vendor payment terms (Vendor Master > Payment terms), set by Accounts ---------- */
/** Every active vendor with its terms and what is still to pay to it. */
function api_billTerms(t) {
  const s = billCan_(t),
    V = raw_("vendors"),
    g = ix_(V),
    due = {};
  billIdx_().list.forEach((b) => {
    if (b.bal > 0.5) {
      const k = lc_(b.vendor);
      due[k] = r2_((due[k] || 0) + b.bal);
    }
  });
  const out = [];
  V.d.forEach((r) => {
    const n = String(g(r, "Vendor Name")).trim();
    if (!n) return;
    out.push({
      row: r[0],
      n: n,
      gst: String(g(r, "GST No.")).trim(),
      terms: String(g(r, "Payment terms")).trim(),
      days: billDays_(g(r, "Payment terms")),
      act: lc_(g(r, "Active")) !== "no",
      bal: due[lc_(n)] || 0,
    });
  });
  out.sort((a, b) => b.act - a.act || a.n.localeCompare(b.n));
  return { list: out, can: canX_(s, "bills", "terms") };
}
/** Save terms: rows = [{row, n, days}] - written as "45 days" ('' clears it). Needs Purchase Bills > terms (or Admin). */
function api_billTermsSave(t, rows, rid) {
  return timed_(rid, () => {
    const s = billCan_(t);
    if (!canX_(s, "bills", "terms"))
      throw new Error(
        "You cannot change vendor payment terms. Ask the Admin to tick Purchase Bills > terms.",
      );
    rows = (Array.isArray(rows) ? rows : []).slice(0, 2000);
    if (!rows.length) throw new Error("Nothing changed.");
    rows.forEach((x) => {
      if (blank_(x.days)) {
        x.v = "";
        return;
      }
      const d = Number(String(x.days).trim());
      if (!(d >= 0 && d <= 365) || Math.floor(d) !== d)
        throw new Error(x.n + ": payment terms must be whole days, 0 to 365.");
      x.v = d + " days";
    });
    return locked_(function () {
      const sh = SpreadsheetApp.getActive().getSheetByName(SH.vendors.s);
      if (!sh) throw new Error("Missing sheet: " + SH.vendors.s);
      ensureCols_(sh, ["Payment terms"]);
      const hd = hdrs_(sh).map((x) => x.toLowerCase()),
        cT = hd.indexOf("payment terms") + 1,
        cN = hd.indexOf("vendor name") + 1,
        last = sh.getLastRow();
      rows.forEach((x) => {
        const r = Number(x.row);
        if (
          !(r >= INV_CFG.firstDataRow) ||
          r > last ||
          lc_(sh.getRange(r, cN).getDisplayValue()) !== lc_(x.n)
        )
          throw new Error(
            "CHANGED: " +
              x.n +
              " moved in Vendor Master - reload and try again.",
          );
        sh.getRange(r, cT).setValue(x.v);
      });
      bust_(["vendors"]);
      return { n: rows.length, by: String(s.u) };
    });
  });
}
