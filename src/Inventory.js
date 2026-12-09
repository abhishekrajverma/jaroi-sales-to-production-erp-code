/* Inventory.gs - Issue / receive many, open PO lines, reorder.
   Same Apps Script project as Code.gs: all files share one global scope.
   Nothing here runs at load time, so file order does not matter. */
/* ---------- Issue / receive many materials in one go (same Issue Slip / same PO) ---------- */
const MANY_LINE = {
  issues: ["Material ID", "Issue Qty"],
  receipts: ["Material ID", "Recd Qty"],
  requirements: ["Material ID", "Required Qty"],
};
function api_addMany_x_(t, key, head, lines) {
  if (!MANY_LINE[key]) throw new Error("Not available on this screen.");
  if (key === "issues" && typeof issViaMr_ === "function" && issViaMr_())
    throw new Error(ISS_MR_MSG);
  const d = access_(t, key);
  if (!d.add) throw new Error("This screen is read only.");
  needNE_(t, key, false);
  head = head || {};
  const me = String(ses_(t).u),
    qk = MANY_LINE[key][1];
  lines = (Array.isArray(lines) ? lines : []).filter(
    (l) =>
      l &&
      (String(l["Material ID"] || "").trim() || String(l[qk] || "").trim()),
  );
  if (!lines.length) throw new Error("Add at least one material.");
  if (lines.length > 150) throw new Error("At most 150 materials in one go.");
  const vs = lines.map((l, i) => {
    const o = {};
    d.add.forEach((f) => {
      o[f[0]] = MANY_LINE[key].indexOf(f[0]) >= 0 ? l[f[0]] : head[f[0]];
    });
    try {
      const v = vals_(d.add, o);
      if (!hasMat_(v["Material ID"]))
        throw new Error(v["Material ID"] + " is not in the Materials master.");
      if (!(v[qk] > 0)) throw new Error(qk + " must be more than 0.");
      return v;
    } catch (e) {
      throw new Error("Line " + (i + 1) + ": " + e.message);
    }
  });
  if (key === "issues" && !vs[0]["Issue Slip/Challan#"])
    throw new Error("Issue Slip / Challan # is required.");
  if (key === "issues") issueWoCheck_(vs[0]["WO#"]);
  if (key === "receipts") {
    rcvPoCheck_(vs.map((v) => ({ id: v["Material ID"], jc: v["JC PO#"] })));
    const ss0 = ses_(t);
    vs.forEach(
      (v) =>
        (v["Vendor"] = rcvVendorFor_(
          ss0,
          v["JC PO#"],
          v["Vendor"],
          "",
          v["Material ID"],
        )),
    );
    rcvVendorCol_();
  }
  // Receive many: a line can reserve what arrives for a WO (an Open allocation, same as the Allocations screen)
  const res =
    key !== "receipts"
      ? []
      : lines
          .map((l, i) => {
            const wo = txt_(l["Reserve WO#"], 40);
            if (!wo) return null;
            const q = blank_(l["Reserve Qty"])
              ? vs[i][qk]
              : num_(l["Reserve Qty"], "Reserve Qty");
            if (!(q > 0))
              throw new Error(
                "Line " + (i + 1) + ": Reserve Qty must be more than 0.",
              );
            if (q > vs[i][qk])
              throw new Error(
                "Line " +
                  (i + 1) +
                  ": cannot reserve more than is received (" +
                  vs[i][qk] +
                  ").",
              );
            return { i: i, wo: wo, q: q };
          })
          .filter(Boolean);
  return locked_(function () {
    const sh = SpreadsheetApp.getActive().getSheetByName(d.s);
    if (key === "issues") {
      // the whole slip is checked against stock (same material on two lines counts once)
      issNeedCheck_(
        vs.map((v) => ({ wo: v["WO#"], mat: v["Material ID"], q: v[qk] })),
      ); // free stock + what is reserved for this WO
    }
    const ids = nextIds_(key, vs.length),
      idh = IDS[key][0],
      hd = hdrs_(sh).map((x) => x.toLowerCase()),
      r0 = nextEmptyRow_(sh, d.k);
    const rows = vs.map((v, i) => {
      const row = hd.map(() => "");
      Object.keys(v).forEach((n) => {
        const c = hd.indexOf(n.toLowerCase());
        if (c < 0) throw new Error(d.s + " is missing header: " + n);
        row[c] = v[n];
      });
      const ci = hd.indexOf(idh.toLowerCase());
      if (ci >= 0) row[ci] = ids[i];
      if (d.by) {
        const b = hd.indexOf(d.by.toLowerCase());
        if (b >= 0) row[b] = me;
      }
      return row;
    });
    if (r0 + rows.length - 1 > sh.getMaxRows())
      sh.insertRowsAfter(sh.getMaxRows(), rows.length + 100);
    sh.getRange(r0, 1, rows.length, hd.length).setValues(rows);
    touch_(
      key,
      rows.map((x, i) => r0 + i),
    );
    const also = [key];
    if (key === "requirements") {
      poStamp_(
        vs.map((v, i) => ({
          row: r0 + i,
          id: ids[i],
          dt: v["Req Dt"],
          mat: v["Material ID"],
        })),
      );
      also.push("pos");
    } // same as one requirement: Purchase sees them at once
    if (
      key === "issues" &&
      allocUse_(
        vs.map((v) => ({ wo: v["WO#"], mat: v["Material ID"], q: v[qk] })),
        "slip " + vs[0]["Issue Slip/Challan#"],
      )
    )
      also.push("allocations");
    if (res.length) {
      const ad = SH.allocations,
        ash = SpreadsheetApp.getActive().getSheetByName(ad.s),
        ah = hdrs_(ash).map((x) => x.toLowerCase()),
        aids = nextIds_("allocations", res.length),
        a0 = nextEmptyRow_(ash, ad.k);
      const put = (row, n, v) => {
        const c = ah.indexOf(n.toLowerCase());
        if (c >= 0) row[c] = v;
      };
      const arows = res.map((x, j) => {
        const v = vs[x.i],
          row = ah.map(() => "");
        put(row, "Alloc ID", aids[j]);
        put(row, "Alloc Dt", v["Receipt Dt"]);
        put(row, "WO#", x.wo);
        put(row, "Material ID", v["Material ID"]);
        put(row, "Allocated Qty", x.q);
        put(row, "Allocation status", "Open");
        put(row, "Allocated by", me);
        put(
          row,
          "Remarks",
          "Reserved on receipt " + ids[x.i] + " - PO " + v["JC PO#"],
        );
        return row;
      });
      if (a0 + arows.length - 1 > ash.getMaxRows())
        ash.insertRowsAfter(ash.getMaxRows(), arows.length + 100);
      ash.getRange(a0, 1, arows.length, ah.length).setValues(arows);
      touch_(
        "allocations",
        arows.map((x, i) => a0 + i),
      );
      also.push("allocations");
    }
    bust_(also);
    return {
      n: rows.length,
      first: ids[0],
      last: ids[ids.length - 1],
      reserved: res.length,
    };
  });
}
function api_addMany(t, key, head, lines, rid) {
  return timed_(rid, () =>
    withView_(key, { _v: 1 }, api_addMany_x_(t, key, head, lines)),
  );
}
/** Receive many: the open lines of a PO (what is still to come), to fill the form in one click. */
/** Every open PO line (still to come) for the receipt forms: the JC PO# picker and the auto-fill. */
function api_openPoLines(t) {
  access_(t, "receipts");
  return Array.from(po_().values())
    .filter((o) => o.jc && o.act !== "cancelled" && o.has && o.bal > 0)
    .map((o) => ({
      jc: String(o.jc).trim(),
      dt: o.jcdt ? fmtDate_(date_(o.jcdt) || o.jcdt) : "",
      vendor: String(o.vendor || "").trim(),
      mat: String(o.mat || "").trim(),
      ord: nv_(o.ord),
      recd: nv_(o.recd),
      bal: nv_(o.bal),
      exp: o.exp ? fmtDate_(date_(o.exp) || o.exp) : "",
      wo: String(o.wo || "").trim(),
    }));
}
/** Vendor of a JC PO# for one material (from Purchase Orders).
 *  The same JC PO# can be on more than one vendor in old data (PO 1, 2, 3, 4, 7 were typed by hand), so the material decides:
 *  1) the PO line of this JC PO# + this Material ID (an open line before a cancelled one);  2) else the only vendor on that JC PO#;
 *  3) else '' - the caller keeps the vendor shown on the receipt form (it is checked to be one of that PO's vendors). */
function rcvPoVen_() {
  if (MEMO_.poven2) return MEMO_.poven2;
  const m = {};
  po_().forEach((x) => {
    const k = x.jc ? jcKey_(String(x.jc).trim()) : "",
      v = String(x.vendor || "").trim();
    if (!k || !v) return;
    (m[k] = m[k] || []).push({
      mat: mk_(x.mat),
      v: v,
      off: x.act === "cancelled",
    });
  });
  return (MEMO_.poven2 = m);
}
function rcvVendors_(jc) {
  const L = rcvPoVen_()[jcKey_(String(jc || "").trim())] || [];
  return L.map((x) => x.v).filter(
    (v, i, a) => a.findIndex((y) => lc_(y) === lc_(v)) === i,
  );
}
function rcvVendor_(jc, id) {
  jc = String(jc || "").trim();
  if (!jc) return "";
  const L = rcvPoVen_()[jcKey_(jc)] || [];
  if (!L.length) return "";
  const M = id ? L.filter((x) => x.mat && x.mat === mk_(id)) : [],
    hit = M.find((x) => !x.off) || M[0];
  if (hit) return hit.v;
  const vs = rcvVendors_(jc);
  return vs.length === 1 ? vs[0] : "";
}
/** Receipts gets a Vendor column the first time it is needed (old sheets do not have it). */
function rcvVendorCol_() {
  const sh = SpreadsheetApp.getActive().getSheetByName(SH.receipts.s),
    h = hdrs_(sh);
  if (h.some((x) => String(x).toLowerCase() === "vendor")) return;
  const ji = h.findIndex((x) => String(x).toLowerCase() === "jc po#");
  if (ji >= 0) sh.insertColumnBefore(ji + 2);
  const c = ji >= 0 ? ji + 2 : h.filter(String).length + 1;
  if (ji < 0 && sh.getMaxColumns() < c)
    sh.insertColumnsAfter(sh.getMaxColumns(), 1);
  sh.getRange(INV_CFG.headerRow, c).setValue("Vendor").setFontWeight("bold");
  HDR_ = {};
  bust_(["receipts"]);
}
function api_poLines(t, jc) {
  access_(t, "receipts");
  jc = String(jc || "").trim();
  if (!jc) return [];
  const P = list_("pos"),
    i = (n) => P.h.indexOf(n) + 1;
  return P.d
    .filter((r) => lc_(r[i("JC PO#")]) === lc_(jc))
    .map((r) => ({
      id: r[i("Material ID")],
      ordered: nv_(r[i("Ordered Qty")]),
      received: nv_(r[i("Received to date")]),
      balance: nv_(r[i("Balance")]),
      wo: r[i("WO#")] || "",
    }))
    .filter((x) => x.id);
}

/** Raises requirements for materials below MSL (see syncReorderRequirements in Inventory Tools). Called by the browser after stock changes. */
function api_reorderCheck(t) {
  ses_(t);
  const c = CacheService.getScriptCache();
  if (c.get("reorder_last")) return { raised: [] }; // ran less than a minute ago (for anyone)
  c.put("reorder_last", "1", 60);
  if (typeof syncReorderRequirements !== "function") return { raised: [] };
  return { raised: syncReorderRequirements(3000) || [] };
}

/* ---------- Duplicate materials ----------
 * Two materials are the same when every column that describes them is the same (Material ID, Rule, Active and Rate are not compared).
 * Case, extra spaces and '-' (= blank) are ignored. New materials are checked on save (one pass over the cached list: no extra sheet reads).
 * Admin > Materials > Duplicates lists the copies already in the sheet and removes them; a copy that is used anywhere is first
 * moved to the material that is kept (every 'Material ID' column of every sheet), so nothing is lost. */
const MAT_DUP_COLS = [
  "Product",
  "Finish",
  "Thickness",
  "Size",
  "Brand",
  "Code",
  "Stage",
  "Unit",
  "Category",
];
function matDupNorm_(x) {
  const v = String(x == null ? "" : x)
    .trim()
    .replace(/^'/, "")
    .toLowerCase()
    .replace(/\s+/g, " ");
  return /^[-.\s]*$/.test(v) ? "" : v;
}
function matDupKeyOf_(get) {
  return MAT_DUP_COLS.map((c) => matDupNorm_(get(c))).join("\u0001");
}
function matDupCheck_(v) {
  const k = matDupKeyOf_((c) => v[c]);
  if (!k.replace(/\u0001/g, "")) return;
  const T = raw_("materials"),
    g = ix_(T);
  const hit = T.d.find((r) => matDupKeyOf_((c) => g(r, c)) === k);
  if (hit)
    throw new Error(
      "This material already exists as " +
        g(hit, "Material ID") +
        " (" +
        [g(hit, "Product"), g(hit, "Brand"), g(hit, "Code")]
          .filter((x) => matDupNorm_(x))
          .join(" - ") +
        "). Nothing was saved - use " +
        g(hit, "Material ID") +
        ".",
    );
}
/** Every sheet that has a 'Material ID' column (except Materials): {sh, col} */
function matRefSheets_() {
  const out = [],
    f = INV_CFG.headerRow;
  SpreadsheetApp.getActive()
    .getSheets()
    .forEach((sh) => {
      if (
        sh.getName() === SH.materials.s ||
        sh.getLastRow() <= f ||
        sh.getLastColumn() < 1
      )
        return;
      const h = sh
          .getRange(f, 1, 1, sh.getLastColumn())
          .getDisplayValues()[0]
          .map((x) => String(x).trim().toLowerCase()),
        c = h.indexOf("material id") + 1;
      if (c) out.push({ sh: sh, col: c });
    });
  return out;
}
function matDupGroups_() {
  const T = raw_("materials"),
    g = ix_(T),
    by = {};
  T.d.forEach((r) => {
    const id = String(g(r, "Material ID")).trim();
    if (!id) return;
    const k = matDupKeyOf_((c) => g(r, c));
    if (!k.replace(/\u0001/g, "")) return;
    (by[k] = by[k] || []).push({
      row: r[0],
      id: id,
      txt: MAT_DUP_COLS.map((c) => String(g(r, c)).trim())
        .filter((x) => matDupNorm_(x))
        .join(" | "),
      active: String(g(r, "Active")).trim(),
      rate: String(g(r, "Rate")).trim(),
    });
  });
  return Object.keys(by)
    .filter((k) => by[k].length > 1)
    .map((k) => by[k].sort((a, b) => a.row - b.row));
}
function api_matDupes(t) {
  admin_(t);
  const G = matDupGroups_();
  if (!G.length) return { groups: [] };
  const ids = {};
  G.forEach((x) => x.forEach((m) => (ids[mk_(m.id)] = { n: 0, where: {} })));
  matRefSheets_().forEach((o) => {
    const n = o.sh.getLastRow() - INV_CFG.firstDataRow + 1;
    if (n <= 0) return;
    o.sh
      .getRange(INV_CFG.firstDataRow, o.col, n, 1)
      .getDisplayValues()
      .forEach((r) => {
        const u = ids[mk_(r[0])];
        if (u) {
          u.n++;
          u.where[o.sh.getName()] = (u.where[o.sh.getName()] || 0) + 1;
        }
      });
  });
  return {
    groups: G.map((x) =>
      x.map((m) =>
        Object.assign(m, {
          used: ids[mk_(m.id)].n,
          where: ids[mk_(m.id)].where,
        }),
      ),
    ),
  };
}
/** fix = [{keep: 'ID', drop: ['ID', ...]}] - moves every use of a dropped ID to the kept one, then deletes the dropped Materials rows. */
function api_matDupFix(t, fix) {
  const s = admin_(t);
  fix = (Array.isArray(fix) ? fix : [])
    .filter((f) => f && f.keep && Array.isArray(f.drop) && f.drop.length)
    .slice(0, 500);
  if (!fix.length) throw new Error("Nothing to remove.");
  return locked_(function () {
    const G = matDupGroups_(),
      grp = {};
    G.forEach((x) => x.forEach((m) => (grp[mk_(m.id)] = x)));
    const map = {},
      rows = [];
    fix.forEach((f) => {
      const kg = grp[mk_(f.keep)];
      if (!kg)
        throw new Error(
          "CHANGED: " + f.keep + " is no longer a duplicate - reload.",
        );
      f.drop.forEach((d) => {
        const m = kg.find((x) => mk_(x.id) === mk_(d));
        if (!m || mk_(d) === mk_(f.keep))
          throw new Error(
            "CHANGED: " + d + " is not a copy of " + f.keep + " - reload.",
          );
        map[mk_(d)] = String(kg.find((x) => mk_(x.id) === mk_(f.keep)).id);
        rows.push(m.row);
      });
    });
    let moved = 0;
    const touched = {};
    matRefSheets_().forEach((o) => {
      const n = o.sh.getLastRow() - INV_CFG.firstDataRow + 1;
      if (n <= 0) return;
      const rg = o.sh.getRange(INV_CFG.firstDataRow, o.col, n, 1),
        v = rg.getValues();
      let ch = 0;
      v.forEach((r) => {
        const to = map[mk_(r[0])];
        if (to) {
          r[0] = to;
          ch++;
        }
      });
      if (ch) {
        rg.setValues(v);
        moved += ch;
        touched[o.sh.getName()] = ch;
      }
    });
    // Opening & MSL keeps one row per material: when the copy had its own row, its qty is added to the kept row
    let merged = 0;
    const osh = SpreadsheetApp.getActive().getSheetByName(SH.opening.s);
    if (osh && touched[SH.opening.s]) {
      const hd = hdrs_(osh).map((x) => x.toLowerCase()),
        cM = hd.indexOf("material id"),
        cQ = hd.indexOf("opening qty (verified)"),
        cS = hd.indexOf("msl"),
        f0 = INV_CFG.firstDataRow,
        n = osh.getLastRow() - f0 + 1;
      const V = osh.getRange(f0, 1, n, hd.length).getValues(),
        first = {},
        kill = [];
      V.forEach((r, i) => {
        const k = mk_(r[cM]);
        if (!k) return;
        if (!(k in first)) {
          first[k] = i;
          return;
        }
        const a = V[first[k]];
        if (cQ >= 0) a[cQ] = (Number(a[cQ]) || 0) + (Number(r[cQ]) || 0);
        if (cS >= 0)
          a[cS] = Math.max(Number(a[cS]) || 0, Number(r[cS]) || 0) || a[cS];
        if (cQ >= 0) osh.getRange(f0 + first[k], cQ + 1).setValue(a[cQ]);
        if (cS >= 0) osh.getRange(f0 + first[k], cS + 1).setValue(a[cS]);
        kill.push(f0 + i);
      });
      kill.sort((a, b) => b - a).forEach((r) => osh.deleteRows(r, 1));
      merged = kill.length;
    }
    const msh = SpreadsheetApp.getActive().getSheetByName(SH.materials.s);
    rows.sort((a, b) => b - a).forEach((r) => msh.deleteRows(r, 1));
    bust_(Object.keys(SH).filter((k) => k !== "inward" && !SH[k].view));
    return {
      removed: rows.length,
      moved: moved,
      merged: merged,
      by: String(s.u),
      where: touched,
    };
  });
}
