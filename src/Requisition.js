/* Requisition.gs - Material Requisition: how production asks inventory for material, day by day.
   Two kinds of line (column Type):
     BOM   = part of the BOM qty still to issue (e.g. BOM 21, today 10). No approval - goes straight to inventory. When issued,
             the BOM line's Issued Qty / Action Status are updated exactly like an issue from the BOM screen.
     Extra = more than the BOM (wastage, rework, design change, short in BOM). Needs a reason and Admin / manager approval.
             When issued it is written to Issues only - the BOM line is NOT changed, so "BOM vs extra" stays clear.
   Asking for more than is left on the BOM splits the line by itself: the BOM part + the extra part.
   Flow: Production raises -> (extra only) manager approves / rejects -> Inventory taps Issue (all filled in) -> Issues + stock.
   Management sees it all on the Requisition dashboard and the day-by-day Issue log.
   One sheet: "Material Requisitions", one row per material line; lines raised together share one MR No (MR-00001).
   Same Apps Script project as Code.gs: all files share one global scope. Nothing here runs at load time. */
const MR_HEAD = [
  "MR No",
  "MR Dt",
  "WO#",
  "Project No",
  "Material ID",
  "Type",
  "BOM Qty",
  "BOM issued",
  "Req Qty",
  "Reason",
  "Remarks",
  "Requested by",
  "Status",
  "Approved Qty",
  "Approved by",
  "Approved on",
  "Approval note",
  "Issued Qty",
  "Issued by",
  "Issued on",
  "Issue IDs",
];
const MR_REASONS = [
  "Short in BOM",
  "Design / size change",
  "Rework / rejection",
  "Wastage / damage",
];
const MR_ST = {
  pend: "Pending approval",
  ok: "Approved",
  part: "Part issued",
  done: "Issued",
  no: "Rejected",
  cancel: "Cancelled",
};
const MR_MAX_LINES = 80,
  MR_BOM = "BOM",
  MR_EXTRA = "Extra",
  MR_BOM_REASON = "As per BOM";
function mrType_(t) {
  return lc_(t) === "bom" ? MR_BOM : MR_EXTRA;
} // rows made before the Type column are extra material

function mrSheet_() {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName(SH.mreqs.s);
  if (!sh) {
    sh = ss.insertSheet(SH.mreqs.s);
    sh.getRange(1, 1, 1, MR_HEAD.length).setValues([
      MR_HEAD.map(
        () =>
          "Material requisitions (extra material after BOM) - made in the web app",
      ),
    ]);
    sh.getRange(INV_CFG.headerRow, 1, 1, MR_HEAD.length)
      .setValues([MR_HEAD])
      .setFontWeight("bold");
    sh.setFrozenRows(INV_CFG.headerRow);
    HDR_ = {};
  }
  const have = hdrs_(sh),
    miss = MR_HEAD.filter((h) => have.indexOf(h) < 0);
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
/** Every requisition line as an object. */
function mrAll_() {
  if (MEMO_.mr) return MEMO_.mr;
  const T = raw_("mreqs"),
    g = ix_(T);
  return (MEMO_.mr = T.d
    .map((r) => ({
      row: r[0],
      mr: String(g(r, "MR No")).trim(),
      dt: g(r, "MR Dt"),
      wo: String(g(r, "WO#")).trim(),
      proj: String(g(r, "Project No")).trim(),
      mat: String(g(r, "Material ID")).trim(),
      type: mrType_(g(r, "Type")),
      bom: nv_(g(r, "BOM Qty")),
      bomi: nv_(g(r, "BOM issued")),
      req: nv_(g(r, "Req Qty")),
      reason: String(g(r, "Reason")).trim(),
      rem: String(g(r, "Remarks")),
      by: String(g(r, "Requested by")).trim(),
      st: String(g(r, "Status")).trim() || MR_ST.pend,
      apq: nv_(g(r, "Approved Qty")),
      apby: String(g(r, "Approved by")),
      apon: g(r, "Approved on"),
      note: String(g(r, "Approval note")),
      isq: nv_(g(r, "Issued Qty")),
      isby: String(g(r, "Issued by")),
      ison: g(r, "Issued on"),
      ids: String(g(r, "Issue IDs")),
    }))
    .filter((x) => x.mr));
}
/** BOM of one WO from Production Information: { MATERIAL: {bom, iss, proj} } (all lines of the same material added up). */
function mrBom_(wo) {
  const P = raw_("prod"),
    g = ix_(P),
    out = {};
  let proj = "",
    found = false;
  P.d.forEach((r) => {
    if (mk_(g(r, INV_CFG.woHeader)) !== mk_(wo)) return;
    found = true;
    if (/^draft$/i.test(String(g(r, "WO Status")).trim())) return;
    const k = mk_(g(r, "Material ID"));
    if (!proj) proj = String(g(r, "Project No")).trim();
    if (!k) return;
    const o = (out[k] = out[k] || {
      id: String(g(r, "Material ID")).trim(),
      bom: 0,
      iss: 0,
    });
    o.bom += nv_(g(r, "Order Qty"));
    o.iss += nv_(g(r, "Issued Qty"));
  });
  // BOM qty already asked on open requisitions (not issued yet) - so two requisitions cannot ask for the same BOM qty
  mrAll_().forEach((x) => {
    if (
      x.type !== MR_BOM ||
      mk_(x.wo) !== mk_(wo) ||
      (x.st !== MR_ST.ok && x.st !== MR_ST.part)
    )
      return;
    const o = out[mk_(x.mat)];
    if (o) o.open = (o.open || 0) + Math.max(0, x.apq - x.isq);
  });
  Object.keys(out).forEach((k) => {
    const o = out[k];
    o.open = o.open || 0;
    o.left = Math.max(0, Math.round((o.bom - o.iss - o.open) * 1000) / 1000);
  });
  return { lines: out, proj: proj, found: found };
}
function mrPerm_(s) {
  return {
    new: canX_(s, "mreqs", "new"),
    approve: canX_(s, "mreqs", "approve"),
    issue: canX_(s, "mreqs", "issue"),
    admin: s.m.indexOf("Admin") >= 0,
  };
}

/** Red count on the Requisition menu: requisitions waiting for THIS user - to issue (inventory) and / or to approve (manager). */
function mrBadge_(s) {
  const c = mrPerm_(s),
    iss = {},
    apr = {};
  mrAll_().forEach((x) => {
    if (c.issue && (x.st === MR_ST.ok || x.st === MR_ST.part)) iss[x.mr] = 1;
    if (c.approve && x.st === MR_ST.pend) apr[x.mr] = 1;
  });
  const ni = Object.keys(iss).length,
    na = Object.keys(apr).length;
  return { n: ni + na, issue: ni, approve: na };
}
function api_mrBadge(t) {
  access_(t, "mreqs");
  return mrBadge_(ses_(t));
}
/** For the screen: what this user may do, the reasons, and the WOs that have a BOM. */
function api_mrMeta(t) {
  access_(t, "mreqs");
  const s = ses_(t),
    P = raw_("prod"),
    g = ix_(P),
    seen = {},
    wos = [];
  P.d.forEach((r) => {
    const w = String(g(r, INV_CFG.woHeader)).trim();
    if (!w || seen[mk_(w)] || /^draft$/i.test(String(g(r, "WO Status")).trim()))
      return;
    seen[mk_(w)] = 1;
    wos.push({ wo: w, proj: String(g(r, "Project No")).trim() });
  });
  return {
    can: mrPerm_(s),
    reasons: MR_REASONS,
    wos: wos.reverse().slice(0, 1500),
    me: String(s.u),
  };
}
/** One WO's BOM for the raise form: BOM qty, issued on the BOM, extra already asked / issued, in stock now. */
function api_mrWo(t, wo) {
  access_(t, "mreqs");
  wo = String(wo || "").trim();
  if (!wo) throw new Error("Choose a WO#.");
  const B = mrBom_(wo);
  if (!B.found) throw new Error("WO " + wo + " has no BOM yet.");
  const ex = {};
  mrAll_().forEach((x) => {
    if (
      x.type !== MR_EXTRA ||
      mk_(x.wo) !== mk_(wo) ||
      x.st === MR_ST.no ||
      x.st === MR_ST.cancel
    )
      return;
    const k = mk_(x.mat);
    const o = (ex[k] = ex[k] || { ask: 0, iss: 0 });
    o.ask += x.req;
    o.iss += x.isq;
  });
  const lines = Object.keys(B.lines).map((k) => {
    const b = B.lines[k],
      e = ex[k] || { ask: 0, iss: 0 };
    let av = null;
    try {
      av = getAvailableQty_(b.id);
    } catch (er) {
      av = null;
    }
    return {
      mat: b.id,
      bom: b.bom,
      iss: b.iss,
      open: b.open,
      left: b.left,
      ask: e.ask,
      xiss: e.iss,
      avail: av,
    };
  });
  return { wo: wo, proj: B.proj, lines: lines };
}

/** Production raises a requisition: one WO, one or more materials, each with the qty needed now.
 *  Up to what is left on the BOM = a BOM line (straight to inventory); anything more = an Extra line (needs a reason + approval). */
function api_mrSave_x_(t, o) {
  needX_(t, "mreqs", "new", "raise a material requisition");
  const s = ses_(t);
  o = o || {};
  const wo = txt_(o.wo, 40);
  if (!wo) throw new Error("Choose the WO#.");
  const rem0 = txt_(o.rem, 300);
  const L = (Array.isArray(o.lines) ? o.lines : []).filter(
    (l) => l && (String(l.mat || "").trim() || String(l.qty || "").trim()),
  );
  if (!L.length) throw new Error("Add at least one material.");
  if (L.length > MR_MAX_LINES)
    throw new Error(
      "At most " + MR_MAX_LINES + " materials in one requisition.",
    );
  return locked_(() => {
    const B = mrBom_(wo);
    if (!B.found) throw new Error("WO " + wo + " has no BOM yet.");
    const seen = {},
      V = [];
    L.forEach((l, i) => {
      const tag = "Line " + (i + 1) + ": ",
        mat = txt_(l.mat, 60);
      if (!mat) throw new Error(tag + "choose a material.");
      if (!hasMat_(mat))
        throw new Error(tag + mat + " is not in the Materials master.");
      if (seen[mk_(mat)])
        throw new Error(
          tag + mat + " is on two lines - put the total on one line.",
        );
      seen[mk_(mat)] = 1;
      const q = num_(l.qty, tag + "Qty");
      if (!(q > 0)) throw new Error(tag + "Qty must be more than 0.");
      const b = B.lines[mk_(mat)] || { bom: 0, iss: 0, left: 0 },
        bq = Math.min(q, b.left),
        xq = Math.round((q - bq) * 1000) / 1000,
        rem = txt_(l.rem, 300) || rem0;
      if (bq > 0)
        V.push({
          mat: String(mat).trim(),
          q: bq,
          type: MR_BOM,
          reason: MR_BOM_REASON,
          rem: rem,
          bom: b.bom,
          iss: b.iss,
        });
      if (xq > 0) {
        const reason = MR_REASONS.find((x) => lc_(x) === lc_(l.reason));
        if (!reason)
          throw new Error(
            tag +
              mat +
              ": " +
              (b.bom
                ? "only " +
                  b.left +
                  " is left on the BOM - choose a reason for the extra " +
                  xq +
                  "."
                : "not on the BOM - choose a reason."),
          );
        if (!b.bom && !rem)
          throw new Error(
            tag +
              mat +
              " is not on the BOM of " +
              wo +
              " - write a note why it is needed.",
          );
        V.push({
          mat: String(mat).trim(),
          q: xq,
          type: MR_EXTRA,
          reason: reason,
          rem: rem,
          bom: b.bom,
          iss: b.iss,
        });
      }
    });
    const sh = mrSheet_(),
      hd = hdrs_(sh).map((x) => x.toLowerCase()),
      id = nextIds_("mreqs", 1)[0],
      r0 = nextEmptyRow_(sh, "MR No"),
      today = bizDay_(0),
      me = String(s.u);
    if (r0 + V.length - 1 > sh.getMaxRows())
      sh.insertRowsAfter(sh.getMaxRows(), V.length + 50);
    const rows = V.map((v) => {
      const row = hd.map(() => ""),
        put = (n, x) => {
          const c = hd.indexOf(n.toLowerCase());
          if (c >= 0) row[c] = x;
        };
      put("MR No", id);
      put("MR Dt", today);
      put("WO#", wo);
      put("Project No", B.proj);
      put("Material ID", v.mat);
      put("Type", v.type);
      put("BOM Qty", v.bom);
      put("BOM issued", v.iss);
      put("Req Qty", v.q);
      put("Reason", v.reason);
      put("Remarks", v.rem);
      put("Requested by", me);
      if (v.type === MR_BOM) {
        put("Status", MR_ST.ok);
        put("Approved Qty", v.q);
        put("Approved by", "Within BOM");
        put("Approved on", today);
      } else put("Status", MR_ST.pend);
      return row;
    });
    sh.getRange(r0, 1, rows.length, hd.length).setValues(rows);
    bust_(["mreqs"]);
    return {
      mr: id,
      n: rows.length,
      bom: V.filter((v) => v.type === MR_BOM).length,
      extra: V.filter((v) => v.type === MR_EXTRA).length,
    };
  });
}
/** Read the lines of one MR inside the lock, straight from the sheet (row numbers must still hold this MR). */
function mrRows_(sh, mr, rows) {
  const hd = hdrs_(sh),
    C = (n) => hd.map((x) => x.toLowerCase()).indexOf(n.toLowerCase()),
    f = INV_CFG.firstDataRow;
  return rows.map((r) => {
    r = Number(r);
    if (!(r >= f) || r > sh.getMaxRows())
      throw new Error(
        "CHANGED: the requisition changed - the screen has been reloaded. Please try again.",
      );
    const v = sh.getRange(r, 1, 1, hd.length).getValues()[0];
    if (String(v[C("MR No")]).trim() !== mr)
      throw new Error(
        "CHANGED: the requisition changed - the screen has been reloaded. Please try again.",
      );
    return { r: r, v: v, C: C, g: (n) => v[C(n)] };
  });
}
/** Admin / manager: approve (with the qty to give, can be less) or reject each line. */
function api_mrDecide_x_(t, mr, lines, note) {
  needX_(t, "mreqs", "approve", "approve requisitions");
  const s = ses_(t);
  mr = String(mr || "").trim();
  note = txt_(note, 300);
  lines = (Array.isArray(lines) ? lines : []).slice(0, MR_MAX_LINES);
  if (!mr || !lines.length) throw new Error("Nothing to decide.");
  if (lines.some((l) => !l.ok) && !note)
    throw new Error(
      "Write a note for the rejected line(s) - production sees it.",
    );
  return locked_(() => {
    const sh = mrSheet_(),
      R = mrRows_(
        sh,
        mr,
        lines.map((l) => l.row),
      ),
      today = bizDay_(0),
      me = String(s.u);
    R.forEach((x, i) => {
      const l = lines[i],
        st = String(x.g("Status")).trim() || MR_ST.pend,
        req = nv_(x.g("Req Qty")),
        tag = x.g("Material ID") + ": ";
      if (st !== MR_ST.pend)
        throw new Error(tag + "already " + st.toLowerCase() + ".");
      let q = "";
      if (l.ok) {
        q = blank_(l.qty) ? req : num_(l.qty, tag + "Approved Qty");
        if (!(q > 0))
          throw new Error(
            tag + "approved qty must be more than 0 (or reject the line).",
          );
        if (q > req)
          throw new Error(
            tag + "cannot approve more than asked (" + req + ").",
          );
      }
      const set = (n, v) => {
        const c = x.C(n);
        if (c >= 0) sh.getRange(x.r, c + 1).setValue(v);
      };
      set("Status", l.ok ? MR_ST.ok : MR_ST.no);
      set("Approved Qty", l.ok ? q : 0);
      set("Approved by", me);
      set("Approved on", today);
      set("Approval note", note);
    });
    bust_(["mreqs"]);
    return {
      mr: mr,
      ok: lines.filter((l) => l.ok).length,
      no: lines.filter((l) => !l.ok).length,
    };
  });
}
/** Inventory issues the approved qty (all or part). Writes Issues rows, so stock goes down like any issue. */
function api_mrIssue_x_(t, mr, lines, slip, to) {
  mr = String(mr || "").trim();
  return mrIssue_(
    t,
    (Array.isArray(lines) ? lines : []).map((l) =>
      Object.assign({}, l, { mr: mr }),
    ),
    slip,
    to,
  );
}
/** Issue many requisitions of ONE WO in one go (one slip): lines = [{mr, row, qty}]. */
function api_mrIssueWo_x_(t, wo, lines, slip, to) {
  wo = String(wo || "").trim();
  lines = Array.isArray(lines) ? lines : [];
  if (!wo) throw new Error("Choose the WO#.");
  if (lines.some((l) => !l || !String(l.mr || "").trim()))
    throw new Error("A line has no requisition number.");
  const r = mrIssue_(t, lines, slip, to, wo);
  return r;
}
function mrIssue_(t, lines, slip, to, onlyWo) {
  needX_(t, "mreqs", "issue", "issue requisitions");
  const s = ses_(t);
  to = txt_(to, 100);
  lines = lines
    .filter((l) => l && !blank_(l.qty) && Number(l.qty) !== 0)
    .map((l) => Object.assign({}, l, { mr: String(l.mr || "").trim() }))
    .slice(0, 300);
  if (!lines.length || lines.some((l) => !l.mr))
    throw new Error("Enter the qty to issue on at least one line.");
  const mrs = lines.map((l) => l.mr).filter((x, i, a) => a.indexOf(x) === i);
  slip =
    txt_(slip, 60) ||
    (mrs.length === 1 ? mrs[0] : mrs[0] + " +" + (mrs.length - 1));
  return locked_(() => {
    const sh = mrSheet_(),
      R = lines.map((l) => mrRows_(sh, l.mr, [l.row])[0]),
      today = bizDay_(0),
      me = String(s.u),
      need = {},
      todo = [];
    R.forEach((x, i) => {
      const st = String(x.g("Status")).trim(),
        mat = String(x.g("Material ID")).trim(),
        tag = mat + ": ";
      if (st !== MR_ST.ok && st !== MR_ST.part)
        throw new Error(
          tag +
            (st === MR_ST.pend
              ? "not approved yet."
              : "is " + st.toLowerCase() + "."),
        );
      const left = nv_(x.g("Approved Qty")) - nv_(x.g("Issued Qty")),
        q = num_(lines[i].qty, tag + "Issue Qty");
      if (!(q > 0)) throw new Error(tag + "issue qty must be more than 0.");
      if (q > left + 1e-9)
        throw new Error(
          tag + "only " + left + " left to issue on this requisition.",
        );
      const wo = String(x.g("WO#")).trim();
      issueWoCheck_(wo, tag);
      if (onlyWo && mk_(wo) !== mk_(onlyWo))
        throw new Error(
          tag + lines[i].mr + " is for WO " + wo + ", not " + onlyWo + ".",
        );
      need[mk_(mat)] = need[mk_(mat)] || { id: mat, q: 0 };
      need[mk_(mat)].q += q;
      todo.push({
        x: x,
        q: q,
        mat: mat,
        wo: wo,
        left: left,
        mr: lines[i].mr,
        type: mrType_(x.g("Type")),
      });
    });
    {
      const seen = {};
      todo.forEach((d) => {
        const k = d.mr + "|" + d.x.r;
        if (seen[k])
          throw new Error(d.mat + " (" + d.mr + ") is on two lines.");
        seen[k] = 1;
      });
    }
    // BOM lines: the qty must still be open on the BOM (it may have been issued from the BOM screen meanwhile)
    const ps = SpreadsheetApp.getActive().getSheetByName(
        INV_CFG.productionSheet,
      ),
      ph = ps ? hdrs_(ps).map((x) => x.toLowerCase()) : [],
      pc = (n) => ph.indexOf(String(n).toLowerCase());
    const pW = pc(INV_CFG.woHeader),
      pM = pc("Material ID"),
      pQ = pc("Order Qty"),
      pI = pc("Issued Qty"),
      pS = pc("Action Status"),
      pWS = pc("WO Status"),
      f0 = INV_CFG.firstDataRow;
    let PV = null;
    const bomRows = (wo, mat) => {
      if (!PV) {
        const n = Math.max(0, ps.getLastRow() - f0 + 1);
        PV = n ? ps.getRange(f0, 1, n, ph.length).getValues() : [];
      }
      const out = [];
      PV.forEach((v, k) => {
        if (
          mk_(v[pW]) === mk_(wo) &&
          mk_(v[pM]) === mk_(mat) &&
          !(pWS >= 0 && /^draft$/i.test(String(v[pWS])))
        )
          out.push({
            row: f0 + k,
            v: v,
            open: (Number(v[pQ]) || 0) - (Number(v[pI]) || 0),
          });
      });
      return out;
    };
    todo
      .filter((d) => d.type === MR_BOM)
      .forEach((d) => {
        if (!ps || pW < 0 || pM < 0 || pQ < 0 || pI < 0)
          throw new Error(
            "Production Information needs WO#, Material ID, Order Qty and Issued Qty columns.",
          );
        d.rows = bomRows(d.wo, d.mat);
        const open = d.rows.reduce((a, r) => a + Math.max(0, r.open), 0);
        if (open + 1e-9 < d.q)
          throw new Error(
            d.mat +
              " (WO " +
              d.wo +
              "): only " +
              open +
              " is still open on the BOM - it was issued from the BOM screen. Issue " +
              open +
              ", or cancel this line.",
          );
      });
    issNeedCheck_(todo.map((d) => ({ wo: d.wo, mat: d.mat, q: d.q }))); // free stock + what is reserved for each WO
    const iss = SpreadsheetApp.getActive().getSheetByName(SH.issues.s);
    if (!iss) throw new Error("Missing sheet: " + SH.issues.s);
    const ih = hdrs_(iss).map((x) => x.toLowerCase()),
      ids = nextIds_("issues", todo.length),
      i0 = nextEmptyRow_(iss, SH.issues.k);
    if (i0 + todo.length - 1 > iss.getMaxRows())
      iss.insertRowsAfter(iss.getMaxRows(), todo.length + 100);
    const rows = todo.map((d, k) => {
      const row = ih.map(() => ""),
        put = (n, v) => {
          const c = ih.indexOf(n.toLowerCase());
          if (c >= 0) row[c] = v;
        };
      put("Issue ID", ids[k]);
      put("Issue Dt", today);
      put("WO#", d.wo);
      put("Material ID", d.mat);
      put("Issue Qty", d.q);
      put("Issue Slip/Challan#", slip);
      put("Issued to", to || String(d.x.g("Requested by")));
      put(
        "Remarks",
        d.type === MR_BOM
          ? "Requisition " + d.mr + " (as per BOM)"
          : "Extra material - " + d.mr + " (" + String(d.x.g("Reason")) + ")",
      );
      put(SH.issues.by, me);
      return row;
    });
    iss.getRange(i0, 1, rows.length, ih.length).setValues(rows);
    // BOM lines: Issued Qty + Action Status on the BOM rows, same wording as an issue from the BOM screen
    const dateTxt = fmtDate_(today);
    todo.forEach((d, k) => {
      if (d.type !== MR_BOM) return;
      let q = d.q;
      d.rows.forEach((r) => {
        if (!(q > 0) || !(r.open > 0)) return;
        const take = Math.min(q, r.open),
          ord = Number(r.v[pQ]) || 0,
          before = Number(r.v[pI]) || 0,
          total = Math.round((before + take) * 1000) / 1000;
        q -= take;
        ps.getRange(r.row, pI + 1).setValue(total);
        r.v[pI] = total;
        r.open -= take;
        if (pS >= 0)
          ps.getRange(r.row, pS + 1).setValue(
            total < ord - 1e-9
              ? "Part issued " +
                  ids[k] +
                  " | " +
                  dateTxt +
                  " | " +
                  total +
                  " of " +
                  ord +
                  " | pending " +
                  Math.round((ord - total) * 1000) / 1000 +
                  " | " +
                  d.mr
              : "Issued " +
                  ids[k] +
                  " | " +
                  dateTxt +
                  " | Qty " +
                  take +
                  (before > 0 ? " | total " + total : "") +
                  " | " +
                  d.mr,
          );
      });
    });
    todo.forEach((d, k) => {
      const x = d.x,
        set = (n, v) => {
          const c = x.C(n);
          if (c >= 0) sh.getRange(x.r, c + 1).setValue(v);
        },
        tot = nv_(x.g("Issued Qty")) + d.q,
        apq = nv_(x.g("Approved Qty"));
      set("Issued Qty", tot);
      set("Status", tot >= apq - 1e-9 ? MR_ST.done : MR_ST.part);
      set("Issued by", me);
      set("Issued on", today);
      set(
        "Issue IDs",
        [String(x.g("Issue IDs") || "").trim(), ids[k]]
          .filter(Boolean)
          .join(", "),
      );
    });
    allocUse_(
      todo.map((d) => ({ wo: d.wo, mat: d.mat, q: d.q })),
      "slip " + slip,
    );
    bust_(
      ["mreqs", "issues"].concat(
        todo.some((d) => d.type === MR_BOM) ? ["prod"] : [],
      ),
    );
    return {
      mr: mrs.join(", "),
      mrs: mrs,
      n: todo.length,
      ids: ids,
      slip: slip,
    };
  });
}
/** Everything still to issue on one WO (all its requisitions), for "Issue for a WO". */
function api_mrWoOpen(t, wo) {
  access_(t, "mreqs");
  wo = String(wo || "").trim();
  const L = mrAll_().filter(
    (x) =>
      (x.st === MR_ST.ok || x.st === MR_ST.part) &&
      (!wo || mk_(x.wo) === mk_(wo)),
  );
  if (!wo) {
    const m = {};
    L.forEach((x) => {
      const k = mk_(x.wo);
      const o = (m[k] = m[k] || { wo: x.wo, proj: x.proj, mrs: {}, n: 0 });
      o.mrs[x.mr] = 1;
      o.n++;
    });
    return {
      wos: Object.keys(m).map((k) => ({
        wo: m[k].wo,
        proj: m[k].proj,
        mrs: Object.keys(m[k].mrs).length,
        n: m[k].n,
      })),
    };
  }
  return {
    wo: wo,
    proj: (L[0] || {}).proj || "",
    lines: L.map((x) => {
      let av = null;
      try {
        av = getAvailableQty_(x.mat);
      } catch (e) {
        av = null;
      }
      return {
        mr: x.mr,
        row: x.row,
        mat: x.mat,
        name: mrName_(x.mat),
        type: x.type,
        reason: x.reason,
        bom: x.bom,
        bomi: x.bomi,
        apq: x.apq,
        isq: x.isq,
        avail: av,
        by: x.by,
        dt: fmtDate_(date_(x.dt) || x.dt),
      };
    }),
  };
}
/** The person who raised it (or an Admin) can cancel lines that are not issued yet. */
function api_mrCancel_x_(t, mr, why) {
  const s = ses_(t);
  access_(t, "mreqs");
  mr = String(mr || "").trim();
  why = txt_(why, 300);
  return locked_(() => {
    const L = mrAll_().filter((x) => x.mr === mr);
    if (!L.length) throw new Error("Requisition " + mr + " not found.");
    if (
      L[0].by.toLowerCase() !== String(s.u).toLowerCase() &&
      s.m.indexOf("Admin") < 0
    )
      throw new Error(
        "Only " + L[0].by + " (who raised it) or an Admin can cancel it.",
      );
    const sh = mrSheet_(),
      R = mrRows_(
        sh,
        mr,
        L.filter(
          (x) => (x.st === MR_ST.pend || x.st === MR_ST.ok) && !(x.isq > 0),
        ).map((x) => x.row),
      );
    if (!R.length)
      throw new Error("Nothing left to cancel - issued lines stay on record.");
    R.forEach((x) => {
      const set = (n, v) => {
        const c = x.C(n);
        if (c >= 0) sh.getRange(x.r, c + 1).setValue(v);
      };
      set("Status", MR_ST.cancel);
      if (why) set("Approval note", "Cancelled: " + why);
    });
    bust_(["mreqs"]);
    return { mr: mr, n: R.length };
  });
}
function api_mrSave(t, o, rid) {
  return timed_(rid, () => api_mrSave_x_(t, o));
}
function api_mrDecide(t, mr, lines, note, rid) {
  return timed_(rid, () => api_mrDecide_x_(t, mr, lines, note));
}
function api_mrIssue(t, mr, lines, slip, to, rid) {
  return timed_(rid, () => api_mrIssue_x_(t, mr, lines, slip, to));
}
function api_mrIssueWo(t, wo, lines, slip, to, rid) {
  return timed_(rid, () => api_mrIssueWo_x_(t, wo, lines, slip, to));
}
/** Admin rule: every issue goes through Requisition (Issues + New / Issue many and BOM Issue are blocked). Script property ISS_VIA_MR. */
function api_mrIssueRule(t, on) {
  const s = ses_(t);
  if (on != null) {
    if (s.m.indexOf("Admin") < 0)
      throw new Error("Only an Admin can change this.");
    PropertiesService.getScriptProperties().setProperty(
      "ISS_VIA_MR",
      on ? "1" : "0",
    );
    bust_(["issues", "prod"]);
  }
  return { on: issViaMr_() };
}
function api_mrCancel(t, mr, why, rid) {
  return timed_(rid, () => api_mrCancel_x_(t, mr, why));
}

/** All lines of one MR, for the detail pop-up. */
function api_mrGet(t, mr) {
  access_(t, "mreqs");
  const s = ses_(t),
    L = mrAll_().filter((x) => x.mr === String(mr || "").trim());
  if (!L.length) throw new Error("Requisition " + mr + " not found.");
  const rows = L.map((x) => {
    let av = null;
    try {
      av = getAvailableQty_(x.mat);
    } catch (e) {
      av = null;
    }
    const rt = rateOf_(x.mat);
    return {
      row: x.row,
      mat: x.mat,
      type: x.type,
      name: mrName_(x.mat),
      bom: x.bom,
      bomi: x.bomi,
      req: x.req,
      reason: x.reason,
      rem: x.rem,
      st: x.st,
      apq: x.apq,
      isq: x.isq,
      avail: av,
      rate: rt === "" ? null : rt,
      ids: x.ids,
    };
  });
  const f = L[0],
    dx =
      L.filter(
        (x) => x.type === MR_EXTRA && x.apby && x.st !== MR_ST.pend,
      )[0] || {}; // who decided the extra lines (BOM lines need no decision)
  return {
    mr: f.mr,
    dt: fmtDate_(date_(f.dt) || f.dt),
    wo: f.wo,
    proj: f.proj,
    by: f.by,
    apby: dx.apby || "",
    apon: dx.apon ? fmtDate_(date_(dx.apon) || dx.apon) : "",
    note: dx.note || "",
    isby:
      L.map((x) => x.isby)
        .filter(Boolean)
        .pop() || "",
    lines: rows,
    can: mrPerm_(s),
    mine: f.by.toLowerCase() === String(s.u).toLowerCase(),
  };
}
function mrName_(id) {
  try {
    return ["Product", "Finish", "Thickness", "Size", "Brand"]
      .map((c) => {
        const v = matVal_(id, c);
        return v === "Not found" ? "" : String(v || "").trim();
      })
      .filter(Boolean)
      .join(" ");
  } catch (e) {
    return "";
  }
}

/** The register (one row per line) - Code.gs VIEW_.mreqs. */
function mrView_() {
  const V = shape_(
    plus_(raw_("mreqs"), [
      "Type",
      "Material",
      "Left to issue",
      "Issued value",
      "Action",
    ]),
    null,
    (x) => {
      const id = x.g("Material ID"),
        st = String(x.g("Status")).trim() || MR_ST.pend,
        apq = nv_(x.g("Approved Qty")),
        isq = nv_(x.g("Issued Qty")),
        rt = rateOf_(id);
      x.s("Material", mrName_(id));
      x.s("Status", st);
      x.s("Type", mrType_(x.g("Type")));
      x.s(
        "Left to issue",
        st === MR_ST.ok || st === MR_ST.part ? Math.max(0, apq - isq) : "",
      );
      x.s(
        "Issued value",
        rt === "" || !(isq > 0) ? "" : Math.round(rt * isq * 100) / 100,
      );
      x.s(
        "Action",
        x.g("MR No") +
          "|" +
          (st === MR_ST.pend
            ? "approve"
            : st === MR_ST.ok || st === MR_ST.part
              ? "issue"
              : "view"),
      );
    },
  );
  return moveFront_(V, [
    "MR No",
    "MR Dt",
    "Status",
    "Action",
    "Type",
    "WO#",
    "Project No",
    "Material ID",
    "Material",
    "Req Qty",
    "Approved Qty",
    "Issued Qty",
    "Left to issue",
    "Reason",
    "Requested by",
    "BOM Qty",
    "BOM issued",
    "Issued value",
    "Remarks",
    "Approved by",
    "Approved on",
    "Approval note",
    "Issued by",
    "Issued on",
    "Issue IDs",
  ]);
}

/* ---- issue log: every issue, day by day (from the Issues sheet) ---- */
/** Where an issue came from, by its Remarks: requisition BOM / requisition extra / BOM screen / other. */
function mrSrc_(rem) {
  rem = String(rem || "");
  const m = rem.match(/\bMR-\d+/i),
    mr = m ? m[0].toUpperCase() : "";
  if (mr)
    return {
      src: /as per BOM/i.test(rem)
        ? "Requisition - BOM"
        : "Requisition - extra",
      mr: mr,
    };
  if (/^Production Information row/i.test(rem))
    return { src: "BOM screen", mr: "" };
  return { src: "Issues screen", mr: "" };
}
function mrIssues_(K0, K1) {
  const T = raw_("issues"),
    g = ix_(T),
    rate = (id) => {
      const r = rateOf_(id);
      return r === "" ? 0 : Number(r);
    },
    out = [];
  T.d.forEach((r) => {
    const dt = g(r, "Issue Dt"),
      k = dk_(dt);
    if (!(k >= K0 && k <= K1)) return;
    const q = nv_(g(r, "Issue Qty"));
    if (!q) return;
    const id = String(g(r, "Material ID")).trim(),
      s = mrSrc_(g(r, "Remarks"));
    out.push({
      k: k,
      dt: fmtDate_(date_(dt) || dt),
      id: String(g(r, "Issue ID")),
      wo: String(g(r, "WO#")).trim(),
      mat: id,
      q: q,
      v: Math.round(q * rate(id) * 100) / 100,
      src: s.src,
      mr: s.mr,
      slip: String(g(r, "Issue Slip/Challan#")),
      to: String(g(r, "Issued to")),
      by: String(g(r, "Issued by")),
    });
  });
  return out.sort((a, b) => b.k - a.k);
}
function api_mrLog(t, from, to) {
  access_(t, "mreqs");
  if (!dashOk_(ses_(t), "mrlog"))
    throw new Error("You do not have access to the Issue log. Ask the admin.");
  const f = date_(from),
    e = date_(to);
  if (!f || !e) throw new Error("Choose a From and To date.");
  if (e < f) throw new Error("To date is before From date.");
  const L = mrIssues_(dk_(f), dk_(e)),
    days = {};
  L.forEach((x) => {
    const d = (days[x.k] = days[x.k] || {
      k: x.k,
      dt: x.dt,
      n: 0,
      bom: 0,
      extra: 0,
      other: 0,
      wos: {},
    });
    d.n++;
    d.wos[x.wo] = 1;
    if (x.src === "Requisition - extra") d.extra += x.v;
    else if (x.src === "Issues screen") d.other += x.v;
    else d.bom += x.v;
  });
  return {
    from: fmtDate_(f),
    to: fmtDate_(e),
    total: L.length,
    rows: L.slice(0, 3000).map((x) =>
      Object.assign({ name: mrName_(x.mat) }, x),
    ),
    days: Object.keys(days)
      .map((k) => days[k])
      .sort((a, b) => b.k - a.k)
      .map((d) => ({
        dt: d.dt,
        n: d.n,
        wos: Object.keys(d.wos).length,
        bom: Math.round(d.bom),
        extra: Math.round(d.extra),
        other: Math.round(d.other),
      })),
  };
}

/* ---- management dashboard ---- */
function api_mrDash(t, from, to) {
  access_(t, "mreqs");
  if (!dashOk_(ses_(t), "mr"))
    throw new Error(
      "You do not have access to the Requisition dashboard. Ask the admin.",
    );
  const f = date_(from),
    e = date_(to);
  if (!f || !e) throw new Error("Choose a From and To date.");
  if (e < f) throw new Error("To date is before From date.");
  const K0 = dk_(f),
    K1 = dk_(e),
    day = 864e5,
    span = Math.round((e - f) / day) + 1;
  if (span > 1100) throw new Error("Choose a range of 3 years or less.");
  const P0 = dk_(new Date(f.getTime() - span * day)),
    P1 = dk_(new Date(f.getTime() - day));
  const L = mrAll_(),
    rate = (id) => {
      const r = rateOf_(id);
      return r === "" ? 0 : Number(r);
    };
  const k = {
      mrs: 0,
      lines: 0,
      pendMr: 0,
      okMr: 0,
      reqV: 0,
      issV: 0,
      rejV: 0,
      noRate: 0,
      bomIssV: 0,
      screenV: 0,
    },
    prev = { mrs: 0, issV: 0 },
    seenP = {},
    seenK = {},
    pendS = {},
    okS = {};
  const byR = {},
    byWo = {},
    byMat = {},
    byP = {},
    months = {};
  L.forEach((x) => {
    const dkx = dk_(x.dt),
      rt = rate(x.mat),
      inP = dkx >= K0 && dkx <= K1,
      X = x.type === MR_EXTRA;
    if (x.st === MR_ST.pend) pendS[x.mr] = 1;
    if (x.st === MR_ST.ok || x.st === MR_ST.part) okS[x.mr] = 1; // open work: always "as of today"
    if (dkx >= P0 && dkx <= P1 && !seenP[x.mr]) {
      seenP[x.mr] = 1;
      prev.mrs++;
    }
    if (!inP || x.st === MR_ST.cancel) return;
    if (!seenK[x.mr]) {
      seenK[x.mr] = 1;
      k.mrs++;
    }
    if (!X) return; // the rest is about EXTRA material only
    k.lines++;
    if (!rt) k.noRate++;
    const rv = x.req * rt,
      iv = x.isq * rt;
    k.reqV += rv;
    if (x.st === MR_ST.no) k.rejV += rv;
    const R = (byR[x.reason || "Other"] = byR[x.reason || "Other"] || {
      n: x.reason || "Other",
      v: 0,
      c: 0,
    });
    R.v += iv;
    R.c++;
    const W = (byWo[mk_(x.wo)] = byWo[mk_(x.wo)] || {
      wo: x.wo,
      proj: x.proj,
      v: 0,
      ask: 0,
      c: 0,
    });
    W.v += iv;
    W.ask += rv;
    W.c++;
    const M = (byMat[mk_(x.mat)] = byMat[mk_(x.mat)] || {
      id: x.mat,
      name: mrName_(x.mat),
      q: 0,
      v: 0,
      c: 0,
    });
    M.q += x.isq;
    M.v += iv;
    M.c++;
    const Pp = (byP[lc_(x.by)] = byP[lc_(x.by)] || {
      n: x.by || "-",
      v: 0,
      c: 0,
    });
    Pp.v += iv;
    Pp.c++;
    const mk = String(dkx).slice(0, 6);
    months[mk] = months[mk] || { ask: 0, iss: 0 };
    months[mk].ask += rv;
  });
  k.pendMr = Object.keys(pendS).length;
  k.okMr = Object.keys(okS).length;
  // issued values come from Issues, by the day they were issued
  mrIssues_(Math.min(K0, P0), K1).forEach((x) => {
    const inP = x.k >= K0 && x.k <= K1;
    if (x.src === "Requisition - extra") {
      if (inP) {
        k.issV += x.v;
        const mk = String(x.k).slice(0, 6);
        months[mk] = months[mk] || { ask: 0, iss: 0 };
        months[mk].iss += x.v;
      } else if (x.k >= P0 && x.k <= P1) prev.issV += x.v;
    } else if (inP && x.src === "Requisition - BOM") k.bomIssV += x.v;
    else if (inP && x.src === "BOM screen") k.screenV += x.v;
  });
  // BOM value of the WOs that needed extra material -> extra % per WO
  const P = raw_("prod"),
    g = ix_(P),
    bomV = {};
  P.d.forEach((r) => {
    const w = mk_(g(r, INV_CFG.woHeader));
    if (!byWo[w]) return;
    bomV[w] =
      (bomV[w] || 0) + nv_(g(r, "Order Qty")) * rate(g(r, "Material ID"));
  });
  const wos = Object.keys(byWo)
    .map((w) => {
      const o = byWo[w],
        b = bomV[w] || 0;
      return {
        wo: o.wo,
        proj: o.proj,
        bom: Math.round(b),
        v: Math.round(o.v),
        ask: Math.round(o.ask),
        c: o.c,
        pct: b ? Math.round((o.v / b) * 1000) / 10 : null,
      };
    })
    .sort((a, b) => b.v - a.v || b.ask - a.ask)
    .slice(0, 15);
  const bomTot = wos.reduce((s, x) => s + x.bom, 0),
    issTot = wos.reduce((s, x) => s + x.v, 0);
  const ml = [];
  for (
    let d = new Date(f.getFullYear(), f.getMonth(), 1);
    d <= e && ml.length < 37;
    d = new Date(d.getFullYear(), d.getMonth() + 1, 1)
  ) {
    const key = d.getFullYear() + ("0" + (d.getMonth() + 1)).slice(-2);
    ml.push({
      m: key.slice(0, 4) + "-" + key.slice(4),
      pur: Math.round((months[key] || {}).ask || 0),
      rcv: Math.round((months[key] || {}).iss || 0),
    });
  }
  const bars = (o, n) =>
    Object.keys(o)
      .map((x) => ({ n: o[x].n, v: Math.round(o[x].v), c: o[x].c }))
      .sort((a, b) => b.v - a.v || b.c - a.c)
      .slice(0, n || 8);
  return {
    from: fmtDate_(f),
    to: fmtDate_(e),
    k: {
      mrs: k.mrs,
      lines: k.lines,
      pendMr: k.pendMr,
      okMr: k.okMr,
      reqV: Math.round(k.reqV),
      issV: Math.round(k.issV),
      rejV: Math.round(k.rejV),
      noRate: k.noRate,
      bomIssV: Math.round(k.bomIssV),
      screenV: Math.round(k.screenV),
      pctBom: bomTot ? Math.round((issTot / bomTot) * 1000) / 10 : null,
    },
    prev: prev,
    reasons: bars(byR),
    people: bars(byP, 6),
    wos: wos,
    months: ml,
    mats: Object.keys(byMat)
      .map((x) => byMat[x])
      .sort((a, b) => b.v - a.v || b.q - a.q)
      .slice(0, 10)
      .map((m) => ({
        id: m.id,
        name: m.name,
        q: Math.round(m.q * 1000) / 1000,
        v: Math.round(m.v),
        c: m.c,
      })),
    reasonsAll: MR_REASONS,
  };
}
