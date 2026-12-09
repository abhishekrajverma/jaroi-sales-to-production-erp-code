/* Purchase.gs - Purchase Orders (ordering, sending, vendors).
   Same Apps Script project as Code.gs: all files share one global scope.
   Nothing here runs at load time, so file order does not matter. */
/* ---------- Purchase: order several lines of a WO from one vendor in one go ----------
 * o = {lines: [{row, fp, qty}], Vendor, Vendor PI#, JC PO#, JC PO Dt, Exp material arrival date, Purchase remarks}
 * Every line gets the same vendor / JC PO# / dates and its own Ordered Qty. Lines already ordered are refused.
 * Adding more lines to an existing JC PO# is fine, as long as it is the same vendor. */
function api_poOrder_x_(t, o) {
  const d = access_(t, "pos"),
    s = ses_(t);
  if (!d.edit) throw new Error("This screen cannot be edited.");
  const lines = Array.isArray(o && o.lines) ? o.lines : [];
  if (!lines.length) throw new Error("Select at least one line.");
  if (lines.length > 200) throw new Error("Order at most 200 lines at a time.");
  const auto =
    blank_(o && o["JC PO#"]) || /^auto/i.test(String(o["JC PO#"]).trim()); // new PO: the number is given under the lock
  const head = vals_(
    d.edit.filter(
      (f) =>
        f[0] !== "Ordered Qty" && f[0] !== "Purchase action" && f[0] !== "Rate",
    ),
    Object.assign({}, o, auto ? { "JC PO#": "AUTO" } : {}),
  );
  ["Vendor", "JC PO#", "JC PO Dt"].forEach((k) => {
    if (blank_(head[k])) throw new Error(k + " is required.");
  });
  if (VENDORS_ACTIVE_().indexOf(String(head["Vendor"])) < 0)
    throw new Error("Pick the vendor from the list.");
  const qty = {};
  const rate = {};
  lines.forEach((l) => {
    const q = num_(l.qty, "Ordered Qty");
    if (!(q > 0))
      throw new Error("Ordered Qty must be more than 0 on every line.");
    qty[Number(l.row)] = q;
    if (blank_(l.rate))
      throw new Error(
        "Rate is required on every line" +
          (l.mat ? " (" + l.mat + ")" : "") +
          ".",
      );
    const r = num_(l.rate, "Rate");
    if (!(r > 0))
      throw new Error(
        "Rate must be more than 0 on every line" +
          (l.mat ? " (" + l.mat + ")" : "") +
          ".",
      );
    rate[Number(l.row)] = r;
  });
  return locked_(function () {
    {
      const ps = SpreadsheetApp.getActive().getSheetByName(SH.pos.s),
        ph = hdrs_(ps); // Rate is required now - make sure the column exists
      if (!ph.some((x) => String(x).toLowerCase() === "rate")) {
        const c = ph.filter(String).length + 1;
        if (ps.getMaxColumns() < c)
          ps.insertColumnsAfter(ps.getMaxColumns(), 1);
        ps.getRange(INV_CFG.headerRow, c)
          .setValue("Rate")
          .setFontWeight("bold");
        HDR_ = {};
      }
    }
    const P = po_();
    if (auto) head["JC PO#"] = jcNext_(P);
    const jc = String(head["JC PO#"]).trim(),
      rows = lines.map((l) => Number(l.row));
    const sh = SpreadsheetApp.getActive().getSheetByName(SH.requirements.s),
      hd = hdrs_(sh);
    const lo = Math.min.apply(null, rows),
      hi = Math.max.apply(null, rows);
    if (hi > sh.getMaxRows())
      throw new Error(
        "CHANGED: That row no longer exists - the screen has been reloaded. Please try again.",
      );
    const rg = sh.getRange(lo, 1, hi - lo + 1, hd.length),
      R = rg.getValues(),
      Dv = rg.getDisplayValues();
    lines.forEach((l) =>
      sameRow_("pos", Number(l.row), l.fp, {
        raw: R[Number(l.row) - lo],
        disp: Dv[Number(l.row) - lo],
      }),
    );
    const done = rows.filter((r) => {
      const x = P.get(r);
      return !x || !x.has || x.jc;
    });
    if (done.length)
      throw new Error(
        "Already ordered: " +
          done
            .map((r) => (P.get(r) || {}).reqId || "row " + r)
            .slice(0, 5)
            .join(", ") +
          ". Reload and pick lines still to buy.",
      );
    let other = null;
    P.forEach((x) => {
      if (
        x.jc &&
        jcKey_(x.jc) === jcKey_(jc) &&
        lc_(x.vendor) !== lc_(head["Vendor"])
      )
        other = x.vendor;
    });
    if (other)
      throw new Error(
        "JC PO# " +
          jc +
          " is already used for " +
          other +
          ". Use a new JC PO# for this vendor.",
      );
    const po = SpreadsheetApp.getActive().getSheetByName(SH.pos.s);
    jcText_();
    rows.forEach((r) =>
      fastWrite_(
        po,
        r,
        Object.assign(
          {},
          head,
          { "Ordered Qty": qty[r], "Purchase action": "Ordered" },
          rate[r] > 0 ? { Rate: rate[r] } : {},
        ),
      ),
    );
    bust_("pos");
    return { jc: jc, lines: rows.length };
  });
}
function VENDORS_ACTIVE_() {
  const v = list_("vendors"),
    ni = v.h.indexOf("Vendor Name") + 1;
  return v.d.map((r) => String(r[ni]));
}
/** Contact details of a vendor from Vendor Master: {name, phone, email, address, gst}. */
function vendorInfo_(name) {
  const v = list_("vendors"),
    g = (n) => {
      const i = v.h.indexOf(n) + 1;
      return (r) => (i ? String(r[i] == null ? "" : r[i]).trim() : "");
    };
  const nm = g("Vendor Name"),
    r = v.d.find((x) => lc_(nm(x)) === lc_(name));
  if (!r) return { name: String(name) };
  const clean = (x) => (x === "-" ? "" : x);
  return {
    name: nm(r),
    phone: clean(g("Phone")(r)),
    phone2: clean(g("Phone 2")(r)),
    email: clean(g("Email")(r)),
    address: clean(g("Address")(r)),
    gst: clean(g("GST No.")(r)),
    contact: clean(g("Contact person")(r)),
  };
}
function api_vendorInfo(t, name) {
  access_(t, "pos");
  return vendorInfo_(name);
}
/** Sends the PO PDF (made in the browser) to the vendor automatically, right after the order is saved:
 *  - WhatsApp (when the WhatsApp Cloud API keys are set - see WHATSAPP SETUP below) to the vendor's Phone,
 *  - email to the vendor's Email in Vendor Master.
 *  Each channel is tried on its own; the answer says what happened so the browser can offer the manual route. */
function api_poSend_x_(t, jc, b64, name, meta) {
  access_(t, "pos");
  const s = ses_(t);
  jc = String(jc || "").trim();
  if (!jc) throw new Error("JC PO# is missing.");
  let vendor = "",
    items = 0,
    exp = "";
  po_().forEach((x) => {
    if (x.jc && jcKey_(x.jc) === jcKey_(jc)) {
      vendor = vendor || x.vendor;
      items++;
      exp = exp || x.exp;
    }
  });
  if (!vendor) throw new Error("JC PO# " + jc + " was not found.");
  if (!b64 || String(b64).length > 8e6)
    throw new Error("The PDF is missing or too large.");
  const v = vendorInfo_(vendor),
    file = String(name || "Jaroi_PO_" + jc + ".pdf").replace(/[^\w. -]+/g, "_");
  const pdf = () =>
    Utilities.newBlob(
      Utilities.base64Decode(String(b64)),
      "application/pdf",
      file,
    );
  const out = { vendor: v, wa: { sent: false }, email: { sent: false } };
  // WhatsApp
  const W = waCfg_();
  if (!W) out.wa.why = "not-set-up";
  else if (!waNum_(v.phone)) out.wa.why = "no-phone";
  else {
    try {
      out.wa = waSendPdf_(W, waNum_(v.phone), pdf(), [
        v.contact || v.name,
        jc,
        String(items),
        exp || "as discussed",
      ]);
      out.wa.to = v.phone;
    } catch (e) {
      out.wa = { sent: false, why: "error", error: e.message };
    }
  }
  // Email
  if (!v.email || !/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(v.email))
    out.email.why = "no-email";
  else if (MailApp.getRemainingDailyQuota() < 1) out.email.why = "quota";
  else {
    try {
      const greet = v.contact ? "Dear " + v.contact + "," : "Dear Sir / Madam,";
      MailApp.sendEmail({
        to: v.email,
        subject: "Purchase Order " + jc + " - Jaroi",
        name: "Jaroi Purchase",
        attachments: [pdf()],
        body:
          greet +
          "\n\nPlease find attached our Purchase Order " +
          jc +
          ".\nKindly confirm the order and the delivery date.\n\nRegards,\n" +
          s.u +
          "\nJaroi - Purchase",
      });
      out.email = { sent: true, to: v.email };
    } catch (e) {
      out.email = { sent: false, why: "error", error: e.message };
    }
  }
  out.emailed = out.email.sent;
  out.to = out.email.to;
  out.why = out.email.why; // older pages read these
  return out;
}
function api_poOrder(t, o, rid) {
  return timed_(rid, () => {
    const r = api_poOrder_x_(t, o); // after the lock: vendor details + the refreshed PO screen
    r.vendor = vendorInfo_(o.Vendor);
    try {
      const l = list_("pos");
      if (l.d.length <= VIEW_BACK_MAX) r.v = l;
    } catch (e) {
      /* the browser reloads instead */
    }
    return r;
  });
}
function api_poSend(t, jc, b64, name, rid) {
  return timed_(rid, () => api_poSend_x_(t, jc, b64, name));
}
/* ---------- Cancel a PO (whole JC PO# or some of its lines) ----------
 * Only the qty not yet received can be cancelled:
 *  - nothing received  -> Purchase action 'Cancelled', Amount becomes 0 (or, with o.reopen, the line goes back to the
 *                         "To buy" list so it can be ordered again from another vendor - its Amount is then blank)
 *  - part received     -> short-closed: Ordered Qty becomes the received qty, so Amount = received x rate
 *  - fully received    -> nothing to cancel, left as it is
 * Every cancel is written to 'Cancelled Qty' and to Purchase remarks (who, when, why, the old qty), so the history stays.
 * Amount, Balance, Open POs, On order stock and the dashboards all follow from these cells automatically.
 * o = {jc, rows:[row,...] (empty = every line of the PO), reason, note, reopen} */
const PO_CXL_WHY = [
  "Vendor cannot supply",
  "Rate / price issue",
  "Delivery delay",
  "Requirement changed",
  "Ordered by mistake",
  "Other",
];
function poCxlCols_() {
  const ss = SpreadsheetApp.getActive(),
    sh = ss.getSheetByName(SH.pos.s),
    have = hdrs_(sh).map((x) => String(x).toLowerCase());
  const miss = ["Cancelled Qty"].filter(
    (h) => have.indexOf(h.toLowerCase()) < 0,
  );
  if (miss.length) {
    const c = hdrs_(sh).filter(String).length + 1;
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
/** What would be cancelled for one JC PO# (used by the browser to show the lines, and again under the lock). */
function poCxlLines_(jc) {
  const out = [];
  po_().forEach((o) => {
    if (!o.has || !o.jc || jcKey_(o.jc) !== jcKey_(jc)) return;
    const ord = nv_(o.ord),
      recd = nv_(o.recd),
      rate = nv_(o.rate),
      off = o.act === "cancelled",
      left = off ? 0 : Math.max(0, r2_(ord - recd));
    out.push({
      row: o.row,
      req: o.reqId,
      mat: o.mat,
      wo: o.wo || "",
      vendor: o.vendor,
      ord: ord,
      recd: recd,
      left: left,
      rate: rate,
      amt: off ? 0 : r2_(ord * rate),
      after: off ? 0 : r2_(Math.min(ord, recd) * rate),
      cancelled: off,
      mode: off
        ? "already"
        : left <= 0
          ? "received"
          : recd > 0
            ? "short"
            : "cancel",
    });
  });
  return out.sort((a, b) => a.row - b.row);
}
function api_poCxlGet(t, jc) {
  const d = access_(t, "pos");
  if (!d.edit) throw new Error("Only Purchase can cancel a PO.");
  jc = String(jc || "").trim();
  if (!jc) throw new Error("JC PO# is missing.");
  const L = poCxlLines_(jc);
  if (!L.length) throw new Error("JC PO# " + jc + " was not found.");
  return { jc: jc, vendor: L[0].vendor, lines: L, why: PO_CXL_WHY };
}
function api_poCancel_x_(t, o) {
  const d = access_(t, "pos"),
    s = ses_(t);
  if (!d.edit) throw new Error("Only Purchase can cancel a PO.");
  o = o || {};
  const jc = String(o.jc || "").trim();
  if (!jc) throw new Error("JC PO# is missing.");
  const reason = txt_(o.reason, 60);
  if (!reason) throw new Error("Pick a reason for the cancel.");
  const note = txt_(o.note, 200);
  if (lc_(reason) === "other" && !note)
    throw new Error("Write the reason in the note.");
  const want = (Array.isArray(o.rows) ? o.rows : [])
    .map(Number)
    .filter((n) => n > 0);
  if (want.length > 300) throw new Error("Cancel at most 300 lines at a time.");
  return locked_(function () {
    const sh = poCxlCols_(),
      L = poCxlLines_(jc);
    if (!L.length) throw new Error("JC PO# " + jc + " was not found.");
    const pick = want.length ? L.filter((l) => want.indexOf(l.row) >= 0) : L;
    if (want.length && pick.length !== want.length)
      throw new Error(
        "CHANGED: Some lines are no longer on PO " +
          jc +
          " - the screen has been reloaded. Please try again.",
      );
    const go = pick.filter((l) => l.mode === "cancel" || l.mode === "short");
    if (!go.length)
      throw new Error(
        "Nothing left to cancel on PO " +
          jc +
          " - the selected lines are already received or cancelled.",
      );
    const who = s.u,
      when = Utilities.formatDate(new Date(), sheetTz_(), "dd-MMM-yyyy"),
      hd = hdrs_(sh),
      ri =
        hd.map((x) => String(x).toLowerCase()).indexOf("purchase remarks") + 1;
    let before = 0,
      after = 0,
      qty = 0,
      n = 0,
      sc = 0,
      ro = 0;
    go.forEach((l) => {
      const old = ri
        ? String(sh.getRange(l.row, ri).getValue() || "").trim()
        : "";
      const tag =
        (l.mode === "short"
          ? "Short-closed " +
            when +
            " by " +
            who +
            ": cancelled " +
            l.left +
            " of " +
            l.ord +
            " (received " +
            l.recd +
            ")"
          : "Cancelled " +
            when +
            " by " +
            who +
            ": " +
            l.ord +
            " qty from PO " +
            jc +
            (o.reopen ? " (sent back to buy again)" : "")) +
        " - " +
        reason +
        (note ? " - " + note : "");
      const rem = txt_((old ? old + " | " : "") + tag, 1000),
        v = { "Cancelled Qty": l.left };
      if (ri) v["Purchase remarks"] = rem;
      if (l.mode === "short") {
        v["Ordered Qty"] = l.recd;
        sc++;
      } else if (o.reopen) {
        Object.assign(v, {
          Vendor: "",
          "Vendor PI#": "",
          "JC PO#": "",
          "JC PO Dt": "",
          "Ordered Qty": "",
          Rate: "",
          "Exp material arrival date": "",
          "Purchase action": "",
          "Cancelled Qty": "",
        });
        ro++;
      } else v["Purchase action"] = "Cancelled";
      const keep = {};
      Object.keys(v).forEach((k) => {
        if (hd.some((h) => String(h).toLowerCase() === k.toLowerCase()))
          keep[k] = v[k];
      });
      fastWrite_(sh, l.row, keep);
      before += l.amt;
      after += l.after;
      qty += l.left;
      n++;
    });
    bust_(["pos", "requirements"]);
    return {
      jc: jc,
      lines: n,
      short: sc,
      reopened: ro,
      qty: r2_(qty),
      before: r2_(before),
      after: r2_(after),
      minus: r2_(before - after),
    };
  });
}
function api_poCancel(t, o, rid) {
  return timed_(rid, () => {
    const r = api_poCancel_x_(t, o);
    try {
      const l = list_("pos");
      if (l.d.length <= VIEW_BACK_MAX) r.v = l;
    } catch (e) {
      /* the browser reloads instead */
    }
    return r;
  });
}

/** JC PO# match that ignores case and leading zeros: "07" (typed in the app) = 7 (what the sheet made of it). */
function jcKey_(s) {
  const v = lc_(s);
  return /^\d+$/.test(v) ? String(Number(v)) : v;
}
/** Keep JC PO# as typed ("07" stays "07", not 7): the column is plain text. Done once (property flag). */
function jcText_() {
  const P = PropertiesService.getScriptProperties();
  if (P.getProperty("JC_TEXT") === "1") return;
  [SH.pos.s, SH.receipts.s].forEach((n) => {
    try {
      const sh = SpreadsheetApp.getActive().getSheetByName(n),
        c =
          hdrs_(sh)
            .map((x) => x.toLowerCase())
            .indexOf("jc po#") + 1;
      if (c)
        sh.getRange(
          INV_CFG.firstDataRow,
          c,
          Math.max(1, sh.getMaxRows() - INV_CFG.firstDataRow + 1),
          1,
        ).setNumberFormat("@");
    } catch (e) {
      /* ignore */
    }
  });
  P.setProperty("JC_TEXT", "1");
}

/* ---------- JC PO# is given by the app: JC-008, JC-009 ... ----------
 * Continues after the highest number already used (old POs 1, 2 ... 7 count too) and never gives a number twice,
 * even if a PO is cancelled or deleted (running counter in Script properties). Called under the save lock. */
const JC_PREFIX = "JC-",
  JC_DIGITS = 3;
function jcNum_(v) {
  const m = String(v == null ? "" : v)
    .trim()
    .match(/^(?:jc\s*-?\s*)?(\d+)$/i);
  return m ? Number(m[1]) : 0;
}
function jcNext_(P) {
  let max = 0;
  (P || po_()).forEach((x) => {
    if (x.jc) max = Math.max(max, jcNum_(x.jc));
  });
  const PR = PropertiesService.getScriptProperties();
  max = Math.max(max, Number(PR.getProperty("seq_jc")) || 0);
  PR.setProperty("seq_jc", String(max + 1));
  return JC_PREFIX + String(max + 1).padStart(JC_DIGITS, "0");
}
/** What the next JC PO# will be (shown in the order form; the real one is given when the order is saved). */
function api_jcPeek(t) {
  access_(t, "pos");
  let max = 0;
  po_().forEach((x) => {
    if (x.jc) max = Math.max(max, jcNum_(x.jc));
  });
  max = Math.max(
    max,
    Number(PropertiesService.getScriptProperties().getProperty("seq_jc")) || 0,
  );
  return JC_PREFIX + String(max + 1).padStart(JC_DIGITS, "0");
}
