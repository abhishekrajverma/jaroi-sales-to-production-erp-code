/* Sales.gs - New Project and Proforma Invoice (furniture, doors, multi-product).
   Same Apps Script project as Code.gs: all files share one global scope.
   Nothing here runs at load time, so file order does not matter. */
const PI_START = 2500;

/* ---------- New Project ----------
 * Columns are managed by Admin (Columns button). Inquiry ID and Work Order are filled by the app.
 * Status = Closed -> the inquiry waits on the Work Orders screen (red count) until accounts create its work order. */
function projSheet_() {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName(SH.projects.s);
  if (!sh) {
    const h = projHead_();
    sh = ss.insertSheet(SH.projects.s);
    sh.getRange(1, 1, 1, h.length).setValues([
      h.map((x) =>
        PROJ_AUTO.indexOf(x) >= 0 || x === PROJ_BY ? "Auto" : "Sales",
      ),
    ]);
    sh.getRange(INV_CFG.headerRow, 1, 1, h.length)
      .setValues([h])
      .setFontWeight("bold");
    sh.setFrozenRows(INV_CFG.headerRow);
    HDR_ = {};
  }
  return sh;
}
function projRules_(sh, row, v) {
  if (v["Initial"]) v["Initial"] = String(v["Initial"]).toUpperCase();
  if (row) {
    // once a work order exists, the inquiry cannot be re-opened by mistake
    const c = headerIndex_(sh, "Work Order"),
      wo = c ? String(sh.getRange(row, c).getDisplayValue()).trim() : "";
    if (wo && "Status" in v && v["Status"] !== "Closed")
      throw new Error(
        "This inquiry already has work order " +
          wo +
          " - its Status stays Closed.",
      );
  }
}
/** Closed inquiries that have no work order yet - the Work Orders screen's red count and "waiting" cards. */
function projClosed_() {
  const T = raw_("projects"),
    g = ix_(T),
    h = T.h.filter((x) => x && PROJ_AUTO.indexOf(x) < 0 && x !== PROJ_FILES); // includes Sales Team Member
  return T.d
    .filter(
      (r) =>
        String(g(r, "Status")).trim() === "Closed" &&
        !String(g(r, "Work Order")).trim(),
    )
    .map((r) => {
      const vals = {};
      h.forEach((n) => {
        const v = g(r, n);
        if (String(v).trim() !== "") vals[n] = String(v);
      });
      return {
        id: String(g(r, "Inquiry ID") || idFor_("projects", r[0])),
        row: r[0],
        vals: vals,
        files: woFiles_(g(r, PROJ_FILES)),
      };
    });
}
function api_projClosed(t) {
  access_(t, "wos");
  return projClosed_();
}
/* ======================= Proforma Invoice (Sales) =======================
 * One row per PI on the "Proforma Invoices" tab. Items, charges, notes and terms are kept as JSON in their columns;
 * the totals are plain columns so the tab is readable on its own. Same sums as the Jaroi estimate sheet:
 *   Furniture total = sum(Qty x Rate);  Packing default 5% of Furniture total;  Total amount = Furniture + Cartage + Installation + Packing;
 *   Taxes default 18% of Total amount;  Grand total = Total amount + Taxes.  */
const PI_HEAD = [
  "PI No",
  "PI Dt",
  "Client ID",
  "Title",
  "Client",
  "Site",
  "Country",
  "Phone#",
  "Inquiry ID",
  "Sales person",
  "Status",
  "Items",
  "Furniture total",
  "Cartage",
  "Installation",
  "Packing",
  "Total amount",
  "Taxes",
  "Grand total",
  "Lines",
  "Charges",
  "Site address",
  "Points",
  "Terms",
  "PI type",
  "Spec",
  "Created by",
  "Created on",
  "Updated on",
  "Version",
  "Change note",
  "Millworks",
  "Payment terms",
  "Product values",
];
const PI_STATUS = ["Draft", "Sent to client", "Accepted", "Cancelled"];
const PI_STATUS_TEAM = ["Draft", "Sent to client"]; // the PI team; Accepted / Cancelled come only from Sales CRM (Client confirmed / Client cancelled)
const PI_MW = ["Kitchen", "Wardrobe", "Vanity"]; // what a Millworks PI is for (the 'Kitchen' PI type)
/** Millworks products ticked on the PI, in the fixed order. */
function piMw_(v) {
  const a = (Array.isArray(v) ? v : String(v || "").split(/[,+\/]/)).map((x) =>
    lc_(String(x).trim()),
  );
  return PI_MW.filter((x) => a.indexOf(lc_(x)) >= 0);
}
/** Value of each product on the PI (before tax) - what Accounts get as the products of the client account.
 *  Furniture = qty x rate, Doors = door totals, Millworks by room (KITCHEN / WARDROBE / VANITY rooms). Charges and discounts = the difference to the PI total before tax. */
function piPv_(lines, kch, base) {
  const v = {},
    add = (n, a) => {
      v[n] = r2_((v[n] || 0) + (Number(a) || 0));
    };
  (lines || []).forEach((l) => {
    if (!l || l.sec != null) return;
    if (piIsK_(l)) {
      const R = String(l.room || "").toUpperCase();
      add(
        /KITCH/.test(R)
          ? "Kitchen"
          : /WARD/.test(R)
            ? "Wardrobe"
            : /VANIT/.test(R)
              ? "Vanity"
              : "Millworks",
        piKAmt_(l, kch || {}),
      );
    } else if (piIsD_(l)) add("Doors", piDoor_(l).tot);
    else add("Furniture", (Number(l.qty) || 0) * (Number(l.rate) || 0));
  });
  const prods = [
    "Furniture",
    "Doors",
    "Kitchen",
    "Wardrobe",
    "Vanity",
    "Millworks",
  ]
    .filter((n) => v[n] > 0)
    .map((n) => ({ n: n, v: v[n] }));
  const diff = r2_((Number(base) || 0) - prods.reduce((a, x) => a + x.v, 0));
  return { p: prods, add: diff > 0 ? diff : 0, disc: diff < 0 ? -diff : 0 };
}
const PI_TITLES = [
  "Mr.",
  "Mrs.",
  "Ms.",
  "Miss",
  "Dr.",
  "Er.",
  "Ar.",
  "Prof.",
  "CA",
  "Adv.",
  "Col.",
  "Capt.",
  "Shri",
  "Smt.",
  "Kumari",
  "M/s.",
];
const IN_STATES = [
  "Andaman and Nicobar Islands",
  "Andhra Pradesh",
  "Arunachal Pradesh",
  "Assam",
  "Bihar",
  "Chandigarh",
  "Chhattisgarh",
  "Dadra and Nagar Haveli and Daman and Diu",
  "Delhi",
  "Goa",
  "Gujarat",
  "Haryana",
  "Himachal Pradesh",
  "Jammu and Kashmir",
  "Jharkhand",
  "Karnataka",
  "Kerala",
  "Ladakh",
  "Lakshadweep",
  "Madhya Pradesh",
  "Maharashtra",
  "Manipur",
  "Meghalaya",
  "Mizoram",
  "Nagaland",
  "Odisha",
  "Puducherry",
  "Punjab",
  "Rajasthan",
  "Sikkim",
  "Tamil Nadu",
  "Telangana",
  "Tripura",
  "Uttar Pradesh",
  "Uttarakhand",
  "West Bengal",
];
/** Sales people for the PI (Admin keeps the list; Script property PI_SALES). */
function piSales_() {
  try {
    const a = JSON.parse(
      PropertiesService.getScriptProperties().getProperty("PI_SALES") || "[]",
    );
    return Array.isArray(a) ? a : [];
  } catch (e) {
    return [];
  }
}
function api_piSales(t, add, del) {
  const s = ses_(t);
  if (s.m.indexOf("Admin") < 0)
    throw new Error("Only an Admin can change the sales person list.");
  let a = piSales_();
  if (add) {
    const n = String(add)
      .trim()
      .replace(/\s+/g, " ")
      .toUpperCase()
      .slice(0, 60);
    if (n.replace(/[^A-Z]/g, "").length < 2)
      throw new Error("Enter a proper name.");
    if (a.some((x) => x === n)) throw new Error(n + " is already in the list.");
    a.push(n);
    a.sort();
  }
  if (del) a = a.filter((x) => x !== String(del).toUpperCase());
  PropertiesService.getScriptProperties().setProperty(
    "PI_SALES",
    JSON.stringify(a),
  );
  return piDefaults_();
}
/** Site address the way Amazon / Flipkart ask for it; returns the JSON to store and one tidy line for the sheet. */
function piAddr_(a) {
  a = a || {};
  const U = (v) =>
    String(v == null ? "" : v)
      .trim()
      .replace(/\s+/g, " ")
      .toUpperCase();
  const o = {
    line1: U(a.line1).slice(0, 120),
    line2: U(a.line2).slice(0, 120),
    landmark: U(a.landmark).slice(0, 80),
    city: U(a.city).slice(0, 60),
    state: U(a.state).slice(0, 60),
    pin: String(a.pin == null ? "" : a.pin).replace(/\s/g, ""),
    country: U(a.country) || "INDIA",
  };
  if (!o.line1 && !o.line2 && !o.landmark && !o.city && !o.pin && !o.state)
    return { o: o, text: "" };
  /* the address is optional - fill what you have; only a pincode that is typed must look right */
  if (o.pin && o.country === "INDIA" && !/^[1-9]\d{5}$/.test(o.pin))
    throw new Error(
      "Site address: Pincode must be 6 digits (e.g. 110074) - or leave it empty.",
    );
  return {
    o: o,
    text: [
      o.line1,
      o.line2,
      o.landmark ? "NEAR " + o.landmark : "",
      o.city + (o.pin ? " - " + o.pin : ""),
      o.state,
    ]
      .filter(Boolean)
      .join(", "),
  };
}
const PI_POINTS = [
  "Foam for the furniture - Sleepwell Memory Foam to be used for all the furniture.",
  "No gate fees/entry fees will be paid by us. It will be in client scope.",
  "Collection of HDHMR during the site works is in our scope and removal of the same from the floor is clients prerogative.",
  "Veneer is included in the estimate @Rs.100/- sq.ft.",
  "Fabric is included in the estimate @Rs.1000/- mtr.",
  "Stone top is upto @Rs.1000/- sq.ft.",
  "Any type of decorative item, decorative lightings are not in our scope.",
].join("\n");
const PI_TERMS = [
  "DESIGNING RELATED TERMS AND CONDITIONS",
  "The shades/colours/designs/textures of various components seen in the 3D rendered images are for presentation purposes only and may vary from the actual and original product. The final Design/drawings provided and approved by the client will be considered final and will be executed at site.",
  "Drawing amendment allowed - 3 times in 2D and 2 times in 3D. Further any changes will be charged at 1000/- (2D) and 3000/- (3D)",
  "Estimate is based on the offered designs.",
  "Any change in drawing/sizes/hardware would impact change in cost.",
  "The colours seen on the monitor/phone/ coloured prints may vary from screen to screen",
  "The variation in veneer is a natural process and should be considered while opting for the same.",
  "There is no guarantee or warranty what so ever on the glass and mirror once the installation is complete and the site handed over.",
  "The props/ accessories shown in the 3D for beautification process is not a part of the quote provided and the company is not liable to supply the same.",
  "By accepting this Estimate, you consent to allowing us to take photographs of the site during its construction and upto 1 month after the project handover for promotional purposes.",
  "Does not include any Fabric, Stone, Electronic Gadgets, Appliances or any Sanitary if any.",
  "No changes in the drawings shall be entertained what so ever once the final sign off Is recd from the team and drawings processed for the production.",
  "",
  "DELIVERY RELATED TERMS AND CONDITIONS",
  "Delivery Timelines- 90 working days to commence from the day of receipt of the advance and final sign off on the drawings by the team and the head designer",
  "30 days storage facility is provided once the deadlines are met post receiving of advance and finalization of drawings after which the client has to bear 1% of the project value per day to use our factory as the storage facility.",
  "",
  "PAYMENT RELATED TERMS AND CONDITIONS",
  "Payment Terms: 50% payment against order, 50% upon factory inspection before dispatch.",
  "Advance is NON-REFUNDABLE.",
  "PDC is subject to realization before dispatch from factory.",
  "Cheque bounce charges - Rs.2,000/- per cheque shall be borne by the client.",
  "Offer Valid for 15 working days only.",
  "Taxes to be charged as per actual/Govt norms.",
].join("\n");
/* ---- Doors PI (from the Jaroi doors estimate sheet) ---- */
/* Rate columns the sales person unticked "In PDF" for (dr door rate, fr frame rate, rate furniture rate) - kept in Charges.hide */
function piHide_(chg, ch) {
  const h = (ch && ch.hide) || {},
    o = {};
  ["dr", "fr", "rate"].forEach((k) => {
    if (h[k]) o[k] = 1;
  });
  if (Object.keys(o).length) chg.hide = o;
}
/* Rate breakup of one furniture item (parts x qty x rate). When given, the item's rate is their sum - worked out again here. Kept with the line; the PDF never shows it. */
function piBk_(l) {
  const a = Array.isArray(l && l.calc) ? l.calc.slice(0, 60) : [];
  const out = a
    .map((c, k) => {
      const q = blank_(c && c.q)
          ? 0
          : num_(c.q, "Breakup part " + (k + 1) + " Qty"),
        r = blank_(c && c.r)
          ? 0
          : num_(c.r, "Breakup part " + (k + 1) + " Rate");
      if (q < 0 || r < 0)
        throw new Error(
          "Breakup part " + (k + 1) + ": values cannot be negative.",
        );
      return { n: txt_(c && c.n, 120), q: q, r: r };
    })
    .filter((c) => c.n || c.q || c.r);
  return out.length ? out : null;
}
function piBkRate_(l, L) {
  const bk = piBk_(l);
  if (bk) return Math.round(bk.reduce((s, c) => s + c.q * c.r, 0) * 100) / 100;
  return blank_(l.rate) ? 0 : num_(l.rate, L + "Rate");
}
const PI_TYPES = ["Furniture", "Doors", "Kitchen"]; // Kitchen = Kitchen / Wardrobe / Vanity (from the K+W+V estimate) - a PI of its own
/* ---- Kitchen / Wardrobe / Vanity PI (from the Jaroi K+W+V estimate sheet) ---- */
const PI_K_FLOORS = ["GF", "1F", "2F", "TF"];
const PI_K_SPEC = {
  carcass: "16.75MM PRELAM CENTURY/GREEN/ACTION HDHMR",
  shutters: "17MM MDF IN CLIENT'S DESIRED FINISH",
  hardware: "AS PER ANNEXURE 1",
  pay: "50% ADVANCE & 50% BEFORE DISPATCH.",
};
const PI_K_HW = {
  // [product, make, rate] - the rate is used for the HARDWARE line amount; the PDF annexure prints product, make and qty per floor
  k: [
    ["HINGES (SOFT CLOSE)", "HETTICH/HAFELE", 500],
    ["QUADRO CHANNEL", "HETTICH/HAFELE", 500],
    ["EXTRA DRAWER", "HETTICH/HAFELE", 500],
    ["INNOTECH", "HETTICH/HAFELE", 6500],
    ["POT N PAN", "HETTICH/HAFELE", 7500],
    ["CORNER FITTING", "IMPORTED", 40000],
    ["SHOCKER", "EBCO", 1000],
    ["LIFT UP FITTING", "IMPORTED", 1000],
    ["DETERGENT HOLDER", "HAFELE", 4000],
    ["DISHRACK", "IMPORTED", 3500],
    ["PANTRY FITTING", "HETTICH/HAFELE", 25000],
    ["BPO", "IMPORTED", 8000],
    ["ROLLING SHUTTER GLASS", "PANS", 19500],
    ["CUTLERY", "IMPORTED", 3000],
    ["WASTE BIN", "AZALEA", 3500],
    ["WICKER BASKET", "IMPORTED", 10000],
    [
      "J & C PROFILE, PVC LEGS & SKIRTING, SHELF PINS, DRAWER MAT, OH BRACKETS",
      "IMPORTED",
      "",
    ],
  ],
  w: [
    ["HINGES (SOFT CLOSE)", "HETTICH/HAFELE", ""],
    ["SLIDING CHANNEL", "HETTICH/HAFELE", ""],
    ["HANDLES @ 600/-", "IMPORTED", ""],
    ["8' LCK W/ROD", "EBCO", ""],
    ["DUST SEAL", "EBCO", ""],
    ["WARDROBE LOCK", "GODREJ/EUROPA", ""],
    ["MAGNETIC CATCHER", "IMPORTED", ""],
    ["DRW HANDLE @ 100/-", "IMPORTED", ""],
    ["DRAWER LOCK", "DORSET/HAFELE", ""],
    ["OVAL ROD W/BRACKET", "IMPORTED", ""],
    ["LED ABOVE HANGING", "IMPORTED", ""],
    ["SHOE FITTING", "IMPORTED", ""],
    ["ACCESSORY FITTING", "IMPORTED", ""],
    ["ROBE HOOKS", "IMPORTED", ""],
    ["QUADRO CHANNEL", "HETTICH/HAFELE", ""],
  ],
};
const PI_CHG_K = [
  { l: "INSTALLATION CHARGES", v: "130/sqf" },
  { l: "FREIGHT/CARTAGE & LABOUR", v: "10000" },
  { l: "PACKING", v: "3%" },
  { l: "BOARDING & LODGING", v: "" },
];
const PI_POINTS_K = [
  "Does not include any Fabric, Stone or Electronic Gadgets.",
  "Installation charges are calculated on the square feet of box & shutters.",
].join("\n");
const PI_TERMS_K = [
  "DESIGNING RELATED TERMS AND CONDITIONS",
  "Estimate is based on designs as per the drawings. Any change to drawing will impact the costing and revise the Estimate.",
  "Drawing amendment allowed - 3 times in 2D and 2 times in 3D. Further amendment charges: Rs.1,000/- (2D) and Rs.3,000/- (3D).",
  "By accepting this Estimate, you consent to allowing us to take photographs of site during its construction and upto 1 month after the project handover for promotional purposes.",
  "",
  "DELIVERY RELATED TERMS AND CONDITIONS",
  "Upon intimation on completion of the production to client, we offer complimentary storage for 15 days; afterwards, a daily storage fee of Rs.1,000/- will be applicable.",
  "",
  "PAYMENT RELATED TERMS AND CONDITIONS",
  "Advance is non refundable.",
  "Offer is valid for 15 working days only.",
  "Cheque bounce charges - Rs.2,000/- per cheque bounce.",
  "Dispatch of material from factory is subject to realisation of PDC before dispatch.",
].join("\n");
const piIsK_ = (l) => !!l && l.k === "K";
function piKHw_(ch, room, floor) {
  const hw = (ch && ch.hw) || {},
    fi = PI_K_FLOORS.indexOf(
      String(floor || "")
        .trim()
        .toUpperCase(),
    );
  if (fi < 0) return 0;
  const R = String(room || "").toUpperCase(),
    L = /WARD/.test(R) ? hw.w : /KITCH/.test(R) ? hw.k : null;
  if (!Array.isArray(L)) return 0;
  return r2_(
    L.reduce(
      (a, x) => a + (Number(x.r) || 0) * (Number((x.q || [])[fi]) || 0),
      0,
    ),
  );
}
/** HARDWARE line with no price = the hardware of that room + floor from Annexure 1 (rate x qty). */
function piKAmt_(l, ch) {
  if (
    /^HARDWARE$/i.test(String(l.product || "").trim()) &&
    (l.rate === "" || l.rate == null)
  )
    return piKHw_(ch, l.room, l.floor);
  return r2_((Number(l.qty) || 0) * (Number(l.rate) || 0));
}
function piChgK_(v, base, sqf, label) {
  v = String(v == null ? "" : v)
    .replace(/[,\s₹]/g, "")
    .toLowerCase();
  if (!v || v === "-") return 0;
  let m = v.match(/^(\d+(?:\.\d+)?)\/(sqf|sqft|sq\.ft|sft)$/);
  if (m) return r2_(Number(m[1]) * sqf);
  m = v.match(/^(\d+(?:\.\d+)?)[*x](\d+(?:\.\d+)?)$/);
  if (m) return r2_(Number(m[1]) * Number(m[2]));
  return pctOrAmt_(v, base, label);
}
/** Same sums as the K+W+V estimate: product value, miscellaneous expenses, total, special discount, final PI amount, trade discount, balance, GST. */
function piMoneyK_(lines, ch) {
  let prod = 0,
    sqf = 0,
    sqfAll = 0;
  lines.filter(piIsK_).forEach((l) => {
    prod += piKAmt_(l, ch);
    const u = String(l.unit || "").toUpperCase();
    if (/^SQ|^SF/.test(u)) {
      sqfAll += Number(l.qty) || 0;
      if (/BOX/.test(String(l.product || "").toUpperCase()))
        sqf += Number(l.qty) || 0;
    }
  });
  if (!sqf) sqf = sqfAll;
  prod = r2_(prod);
  let misc = 0;
  const list = (ch.list || []).map((c) => {
    const a = piChgK_(c.v, prod, sqf, c.l || "Charge");
    misc += a;
    return a;
  });
  misc = r2_(misc);
  const tot = r2_(prod + misc),
    sd = pctOrAmt_(ch.sdisc, tot, "Special discount"),
    fin = r2_(tot - sd),
    td = pctOrAmt_(ch.tdisc, fin, "Trade discount"),
    bal = r2_(fin - td),
    tax = pctOrAmt_(ch.taxes, bal, "Taxes");
  return {
    fur: prod,
    prod: prod,
    misc: misc,
    list: list,
    sqf: sqf,
    tot: tot,
    sd: sd,
    fin: fin,
    td: td,
    bal: bal,
    cart: 0,
    inst: 0,
    pack: 0,
    tax: tax,
    grand: r2_(bal + tax),
  };
}
const PI_SPEC_DOORS =
  "52 MM THICK DOOR IN THE COMBINATION OF VENEER, FLUSH DOOR, HDMR ETC. FINISHED IN PU MATT ON BOTH SIDES. DOOR FRAME AND 75MM ARCHITRAVE IN VENEER WITH DESIGN SHOWN IN THE IMAGE.";
const PI_POINTS_DOORS = [
  "Any type of Door hardware or Accessories are not included in the above price.",
  "No gate fees/entry fees will be paid by us. It will be in client scope.",
  "Collection of HDHMR during the site works is in our scope and removal of the same from the floor is clients prerogative.",
  "No Sliding doors are included.",
  "Concealed hinges slotting @Rs.3000/- PP.",
  "Concealed door closer slotting @Rs.5000/- PP.",
  "Veneer is upto @Rs.100/- sq.ft.",
  'Price is based on a 6" thick door frame; frames exceeding 6" thickness will be charged additionally as applicable.',
  "Any gap between the door frame and wall shall kindly be filled and finished by the client.",
].join("\n");
const PI_TERMS_DOORS = [
  "DESIGNING RELATED TERMS AND CONDITIONS",
  "The shades/colours/designs/textures of various components seen in the 3D rendered images are for presentation purposes only and may vary from the actual and original product. The final Design/drawings provided and approved by the client will be considered final and will be executed at site.",
  "Drawing amendment allowed - 3 times in 2D and 2 times in 3D. Further any changes will be charged at 1000/- (2D) and 3000/- (3D)",
  "Estimate is based on the offered designs.",
  "Any change in drawing/sizes/hardware would impact change in cost.",
  "The colours seen on the monitor/phone/ coloured prints may vary from screen to screen",
  "The variation in veneer is a natural process and should be considered while opting for the same.",
  "There is no guarantee or warranty what so ever on the glass and mirror once the installation is complete and the site handed over.",
  "By accepting this Estimate, you consent to allowing us to take photographs of the site during its construction and upto 1 month after the project handover for promotional purposes.",
  "",
  "DELIVERY RELATED TERMS AND CONDITIONS",
  "30 days storage facility is provided once the deadlines are met post receiving of advance and finalization of drawings after which the client has to bear 1% of the project value per day to use our factory as the storage facility.",
  "",
  "PAYMENT RELATED TERMS AND CONDITIONS",
  "Payment Terms: 50% payment against order, 50% upon factory inspection before dispatch.",
  "Advance is NON-REFUNDABLE.",
  "PDC is subject to realization before dispatch from factory.",
  "Cheque bounce charges - Rs.2,000/- per cheque shall be borne by the client.",
  "Offer Valid for 15 working days only.",
  "Taxes to be charged as per actual/Govt norms.",
].join("\n");
const PI_CHG_DOORS = [
  { l: "UPCHARGE OF C2C VENEER", v: "" },
  { l: "INSTALLATION OF GLASS PANELS @6000/GLASS PANEL", v: "" },
  { l: "INSTALLATION @3000/DOOR", v: "3000/door" },
  { l: "CARTAGE", v: "" },
  { l: "PACKING", v: "5%" },
];
/** Door line sums - same formulas as the doors estimate sheet: door area = H x W (sq.ft), frame = H + H + W (running ft). Typed areas win over the automatic ones. */
function piDoor_(l) {
  const h = Number(l.h) || 0,
    w = Number(l.w) || 0,
    da = l.da === "" || l.da == null ? r2_(h * w) : Number(l.da) || 0,
    fa = l.fa === "" || l.fa == null ? r2_(h + h + w) : Number(l.fa) || 0;
  const dp = r2_(da * (Number(l.dr) || 0)),
    fp = r2_(fa * (Number(l.fr) || 0)),
    amt = r2_(dp + fp);
  return {
    da: da,
    fa: fa,
    dp: dp,
    fp: fp,
    amt: amt,
    tot: r2_(amt * (Number(l.qty) || 0)),
  };
}
/** One doors charge: 2500, 5% (of the product total), 3000/door (x total doors) or 2*6000. */
function piChgD_(v, base, doors, label) {
  v = String(v == null ? "" : v)
    .replace(/[,\s₹]/g, "")
    .toLowerCase();
  if (!v || v === "-") return 0;
  let m = v.match(/^(\d+(?:\.\d+)?)\/(door|doors|pc|pcs|nos)$/);
  if (m) return r2_(Number(m[1]) * doors);
  m = v.match(/^(\d+(?:\.\d+)?)[*x](\d+(?:\.\d+)?)$/);
  if (m) return r2_(Number(m[1]) * Number(m[2]));
  return pctOrAmt_(v, base, label);
}
/** A doors line (or a doors section heading); everything else in Lines is a furniture line. */
const piIsD_ = (l) =>
  !!l &&
  l.k !== "K" &&
  l.k !== "F" &&
  (l.k === "D" || l.sec != null || l.unit != null);
/** Sums when the PI has doors (alone or with furniture): product total = furniture (Qty x Rate) + doors; charges are a list. */
function piMoneyD_(lines, ch) {
  let furn = 0,
    door = 0,
    doors = 0;
  lines.forEach((l) => {
    if (!piIsD_(l)) furn += r2_((Number(l.qty) || 0) * (Number(l.rate) || 0));
    else if (l.sec == null) {
      door += piDoor_(l).tot;
      doors += Number(l.qty) || 0;
    }
  });
  furn = r2_(furn);
  door = r2_(door);
  const fur = r2_(furn + door);
  let add = 0;
  const list = (ch.list || []).map((c) => {
    const a = piChgD_(c.v, fur, doors, c.l || "Charge");
    add += a;
    return a;
  });
  const tot = r2_(fur + add),
    tax = pctOrAmt_(ch.taxes, tot, "Taxes");
  return {
    fur: fur,
    furn: furn,
    door: door,
    doors: doors,
    list: list,
    cart: 0,
    inst: 0,
    pack: 0,
    tot: tot,
    tax: tax,
    grand: r2_(tot + tax),
  };
}
const PI_BANK = {
  bank: "HDFC BANK LTD",
  branch: "CC 31, KALKAJI, ND",
  ifsc: "HDFC0000271",
  company: "JAROI INTERIORS",
  type: "CURRENT",
  account: "50200039900711",
};
/** Payment terms of Client Accounts (T1, T2 ...) - the sales person picks one on the PI, Accounts get it with the won deal. */
function piPayTerms_() {
  try {
    return accTerms_().map((x) => ({
      id: x.id,
      name: x.name,
      stages: x.stages,
    }));
  } catch (e) {
    return [];
  }
}
function piDefaults_() {
  const P = PropertiesService.getScriptProperties();
  let bank = PI_BANK;
  try {
    const b = JSON.parse(P.getProperty("PI_BANK") || "null");
    if (b && b.account) bank = b;
  } catch (e) {}
  bank = Object.keys(PI_BANK).reduce(
    (a, k) => ((a[k] = String(bank[k] || "").toUpperCase()), a),
    {},
  );
  return {
    points: P.getProperty("PI_POINTS") || PI_POINTS,
    terms: P.getProperty("PI_TERMS") || PI_TERMS,
    status: PI_STATUS,
    statusTeam: PI_STATUS_TEAM,
    mw: PI_MW,
    payTerms: piPayTerms_(),
    payTerm: P.getProperty("ACC_TERM") || "T2",
    bank: bank,
    titles: PI_TITLES,
    states: IN_STATES,
    sales: piSales_(),
    types: PI_TYPES,
    doors: {
      points: P.getProperty("PI_POINTS_DOORS") || PI_POINTS_DOORS,
      terms: P.getProperty("PI_TERMS_DOORS") || PI_TERMS_DOORS,
      spec: P.getProperty("PI_SPEC_DOORS") || PI_SPEC_DOORS,
      charges: PI_CHG_DOORS,
    },
    kitchen: {
      points: P.getProperty("PI_POINTS_K") || PI_POINTS_K,
      terms: P.getProperty("PI_TERMS_K") || PI_TERMS_K,
      spec: piJson_(P.getProperty("PI_SPEC_K"), PI_K_SPEC),
      charges: PI_CHG_K,
      floors: PI_K_FLOORS,
      hw: piJson_(P.getProperty("PI_HW_K"), {
        k: PI_K_HW.k.map((x) => ({
          p: x[0],
          m: x[1],
          r: x[2],
          q: ["", "", "", ""],
        })),
        w: PI_K_HW.w.map((x) => ({
          p: x[0],
          m: x[1],
          r: x[2],
          q: ["", "", "", ""],
        })),
      }),
    },
    cover: !!P.getProperty("PI_COVER_ID"),
  };
}
function piJson_(v, d) {
  try {
    const o = JSON.parse(v || "null");
    return o == null ? d : o;
  } catch (e) {
    return d;
  }
}
function api_piDefaults(t, points, terms, type, spec) {
  const s = ses_(t);
  if (points == null) {
    access_(t, "pis");
    return piDefaults_();
  }
  if (s.m.indexOf("Admin") < 0)
    throw new Error(
      "Only an Admin can change the default notes, terms and bank details.",
    );
  const P = PropertiesService.getScriptProperties();
  if (type === "Kitchen") {
    P.setProperty("PI_POINTS_K", String(points).slice(0, 8000));
    P.setProperty("PI_TERMS_K", String(terms || "").slice(0, 8000));
    if (spec && typeof spec === "object") {
      if (spec.spec)
        P.setProperty("PI_SPEC_K", JSON.stringify(piKSpec_(spec.spec)));
      if (spec.hw)
        P.setProperty("PI_HW_K", JSON.stringify(piKHwClean_(spec.hw, true)));
    }
    return piDefaults_();
  }
  if (type === "Doors") {
    P.setProperty("PI_POINTS_DOORS", String(points).slice(0, 8000));
    P.setProperty("PI_TERMS_DOORS", String(terms || "").slice(0, 8000));
    if (spec != null)
      P.setProperty("PI_SPEC_DOORS", String(spec).toUpperCase().slice(0, 2000));
    return piDefaults_();
  }
  P.setProperty("PI_POINTS", String(points).slice(0, 8000));
  P.setProperty("PI_TERMS", String(terms || "").slice(0, 8000));
  return piDefaults_();
}
/** Bank details printed on every PI - Admin only, always in CAPS. */
function api_piBank(t, bank) {
  const s = ses_(t);
  if (s.m.indexOf("Admin") < 0)
    throw new Error("Only an Admin can change the bank details.");
  const b = {};
  Object.keys(PI_BANK).forEach(
    (k) => (b[k] = String(txt_((bank || {})[k], 80) || "").toUpperCase()),
  );
  if (!b.bank || !b.account) throw new Error("Bank and Account# are required.");
  if (!/^[A-Z]{4}0[A-Z0-9]{6}$/.test(b.ifsc))
    throw new Error("IFSC must be 11 characters, like HDFC0000271.");
  PropertiesService.getScriptProperties().setProperty(
    "PI_BANK",
    JSON.stringify(b),
  );
  return piDefaults_();
}
/** Reference image from a web link (Google Images: right-click > Copy image address). The browser cannot read other sites' pictures, so the server fetches it once. */
function api_piImgUrl(t, url) {
  access_(t, "pis");
  url = String(url || "").trim();
  if (!/^https?:\/\/[^\s]+$/i.test(url))
    throw new Error("Paste a full image link starting with http.");
  let r;
  try {
    r = UrlFetchApp.fetch(url, {
      muteHttpExceptions: true,
      followRedirects: true,
      validateHttpsCertificates: true,
      headers: { "User-Agent": "Mozilla/5.0 (Jaroi PI)", Accept: "image/*" },
    });
  } catch (e) {
    throw new Error(
      "Could not open that link: " + String(e.message || e).slice(0, 120),
    );
  }
  const code = r.getResponseCode();
  if (code >= 400)
    throw new Error(
      "That link did not give a picture (error " +
        code +
        '). Right-click the image and use "Copy image address".',
    );
  const b = r.getBlob(),
    mime = String(b.getContentType() || "").toLowerCase(),
    by = b.getBytes();
  if (!/^image\//.test(mime) || /svg/.test(mime))
    throw new Error(
      'That link is a web page, not a picture. Right-click the image itself and use "Copy image address".',
    );
  if (by.length > 10 * 1024 * 1024)
    throw new Error("That picture is too large (over 10 MB).");
  return { mime: mime, data: Utilities.base64Encode(by) };
}
function piSheet_() {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName(SH.pis.s);
  if (!sh) {
    sh = ss.insertSheet(SH.pis.s);
    sh.getRange(1, 1, 1, PI_HEAD.length).setValues([
      PI_HEAD.map((h, i) =>
        i < 10
          ? "Proforma invoice"
          : i < 18
            ? "Auto (totals)"
            : i < 22
              ? "Details (JSON)"
              : "Auto",
      ),
    ]);
    sh.getRange(INV_CFG.headerRow, 1, 1, PI_HEAD.length)
      .setValues([PI_HEAD])
      .setFontWeight("bold");
    sh.setFrozenRows(INV_CFG.headerRow);
    HDR_ = {};
  }
  const have = hdrs_(sh),
    miss = PI_HEAD.filter((h) => have.indexOf(h) < 0);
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
/** The sums of one PI (same as the estimate sheet). */
function piMoney_(lines, ch) {
  let fur = 0;
  lines.forEach((l) => (fur += r2_(l.qty * l.rate)));
  fur = r2_(fur);
  const cart = pctOrAmt_(ch.cartage, fur, "Cartage"),
    inst = pctOrAmt_(ch.installation, fur, "Installation"),
    pack = pctOrAmt_(ch.packing, fur, "Packing");
  const tot = r2_(fur + cart + inst + pack),
    tax = pctOrAmt_(ch.taxes, tot, "Taxes");
  return {
    fur: fur,
    cart: cart,
    inst: inst,
    pack: pack,
    tot: tot,
    tax: tax,
    grand: r2_(tot + tax),
  };
}
function api_piSave_x_(t, o) {
  access_(t, "pis");
  const s = ses_(t);
  o = o || {};
  needNE_(t, "pis", !!String(o.pi || "").trim());
  const UP = (v) => String(v == null ? "" : v).toUpperCase();
  const client = UP(txt_(o.client, 120)).replace(/\s+/g, " ");
  if (!client) throw new Error("Client name is required.");
  const title =
    PI_TITLES.indexOf(String(o.title || "")) >= 0 ? String(o.title) : "";
  if (!title) throw new Error("Choose a title (Mr., Mrs., M/s. ...).");
  const SL = piSales_(),
    sales = UP(o.sales).trim();
  if (!sales) throw new Error("Sales person is required.");
  if (SL.length && SL.indexOf(sales) < 0)
    throw new Error(
      "Sales person " +
        sales +
        " is not in the list - ask the Admin to add the name.",
    );
  const addr = piAddr_(o.addr);
  const dt = date_(o.dt) || today_();
  /* one PI can hold several products (Furniture + Doors) - stored as 'Furniture + Doors' */
  const tw = (
    Array.isArray(o.types)
      ? o.types
      : String(o.type || "Furniture").split(/[+,]/)
  ).map((x) => String(x).trim());
  const types = PI_TYPES.filter((x) => tw.indexOf(x) >= 0);
  if (!types.length)
    throw new Error("Choose what the PI is for (Furniture / Doors / Kitchen).");
  const type = types.join(" + "),
    hasD = types.indexOf("Doors") >= 0,
    hasF = types.indexOf("Furniture") >= 0,
    hasK = types.indexOf("Kitchen") >= 0;
  /* Kitchen can sit with Furniture / Doors on one PI: kitchen lines + their own charges (Charges.kc), furniture / doors lines + the usual charges; the totals add up. */
  const kOnly = hasK && !hasF && !hasD,
    src = Array.isArray(o.lines) ? o.lines : [];
  let lines = [],
    chg = {},
    M = null,
    KL = [],
    KC = null,
    MK = null;
  if (hasK) {
    const N = (v, lab) => (blank_(v) ? "" : num_(v, lab));
    lines = src
      .filter(piIsK_)
      .map((l, i) => {
        const L = "Line " + (i + 1) + " ",
          more = piMore_(l),
          img = piImg1_(l.img) || more.shift() || null;
        const d = {
          k: "K",
          floor: UP(txt_(l.floor, 20)).trim(),
          room: UP(txt_(l.room, 60)).trim(),
          product: UP(txt_(l.product, 80)).trim(),
          code: UP(txt_(l.code, 30)).trim(),
          finish: UP(
            String(l.finish == null ? "" : l.finish)
              .trim()
              .slice(0, 600),
          ),
          qty: N(l.qty, L + "Qty"),
          unit: UP(txt_(l.unit, 12)).trim(),
          rate: N(l.rate, L + "Price"),
          img: img,
          n: i + 1,
        };
        if (more.length) d.more = more;
        return !d.product && !d.finish && d.qty === "" && d.rate === "" && !img
          ? null
          : d;
      })
      .filter(Boolean);
    if (!lines.length)
      throw new Error("Add at least one line (floor, room, product).");
    lines.forEach((l) => {
      const L = "Line " + l.n + ": ";
      if (!l.product) throw new Error(L + "Product is required.");
      if (!l.room)
        throw new Error(L + "Room is required (KITCHEN / WARDROBE / VANITY).");
      if ((l.qty !== "" && l.qty < 0) || (l.rate !== "" && l.rate < 0))
        throw new Error(L + "values cannot be negative.");
      delete l.n;
    });
    const ch = (kOnly ? o.charges : o.charges && o.charges.kc) || {};
    chg = {
      list: (Array.isArray(ch.list) ? ch.list : [])
        .map((c) => ({
          l: UP(txt_(c.l, 120)).trim(),
          v: String(c.v == null ? "" : c.v)
            .trim()
            .slice(0, 30),
        }))
        .filter((c) => c.l || c.v),
      sdisc: String(ch.sdisc == null ? "" : ch.sdisc)
        .trim()
        .slice(0, 30),
      tdisc: String(ch.tdisc == null ? "" : ch.tdisc)
        .trim()
        .slice(0, 30),
      taxes: String(ch.taxes == null ? "" : ch.taxes)
        .trim()
        .slice(0, 30),
      kspec: piKSpec_(ch.kspec),
      hw: piKHwClean_(ch.hw),
    };
    chg.list.forEach((c, k) => {
      if (!c.l)
        throw new Error("Expense " + (k + 1) + ": write what it is for.");
    });
    M = piMoneyK_(lines, chg);
    KL = lines;
    KC = chg;
    MK = M;
  }
  if (hasD) {
    const N = (v, lab) => (blank_(v) ? "" : num_(v, lab));
    lines = src
      .filter((l) => !piIsK_(l))
      .map((l, i) => {
        if (!piIsD_(l)) {
          if (!hasF || !l) return null;
          const L = "Furniture line " + (i + 1) + " ";
          const f = {
            k: "F",
            product: UP(txt_(l.product, 80)).trim(),
            desc: String(l.desc == null ? "" : l.desc)
              .trim()
              .slice(0, 1500),
            size: txt_(l.size, 300),
            qty: blank_(l.qty) ? 0 : num_(l.qty, L + "Qty"),
            rate: piBkRate_(l, L),
            img: piImg1_(l.img),
            more: piMore_(l),
            n: i + 1,
          };
          const bk = piBk_(l);
          if (bk) f.calc = bk;
          if (!f.img && f.more.length) f.img = f.more.shift();
          if (!f.more.length) delete f.more;
          return !f.product && !f.desc && !f.qty && !f.rate && !f.img
            ? null
            : f;
        }
        if (l.sec != null) {
          const t = UP(txt_(l.sec, 100)).trim();
          return t ? { k: "D", sec: t } : null;
        }
        const L = "Line " + (i + 1) + " ",
          more = piMore_(l),
          img = piImg1_(l.img) || more.shift() || null;
        const d = {
          k: "D",
          unit: UP(txt_(l.unit, 40)).trim(),
          h: N(l.h, L + "Height"),
          w: N(l.w, L + "Width"),
          da: N(l.da, L + "Door area"),
          fa: N(l.fa, L + "Frame area"),
          dr: N(l.dr, L + "Door rate"),
          fr: N(l.fr, L + "Frame rate"),
          qty: N(l.qty, L + "Qty"),
          note: UP(txt_(l.note, 200)),
          img: img,
          n: i + 1,
        };
        if (more.length) d.more = more;
        return !d.unit && d.h === "" && d.w === "" && !img && !d.note
          ? null
          : d;
      })
      .filter(Boolean);
    if (!lines.some((l) => l.k === "D" && l.sec == null))
      throw new Error("Add at least one door.");
    if (hasF && !lines.some((l) => l.k === "F"))
      throw new Error("Add at least one furniture item (or untick Furniture).");
    lines.forEach((l) => {
      if (l.k !== "F") return;
      const L = "Furniture line " + l.n + ": ";
      if (!l.product) throw new Error(L + "Product is required.");
      if (!(l.qty > 0)) throw new Error(L + "Qty must be more than 0.");
      if (l.rate < 0) throw new Error(L + "Rate cannot be negative.");
      delete l.n;
    });
    lines.forEach((l) => {
      if (l.sec != null || l.k === "F") return;
      const L = "Line " + l.n + ": ";
      if (!l.unit) throw new Error(L + "Unit No. is required (e.g. D1).");
      if (!(l.qty > 0)) throw new Error(L + "Qty must be more than 0.");
      if (!(l.h > 0) || !(l.w > 0))
        throw new Error(L + "Height and Width are required.");
      ["dr", "fr", "da", "fa"].forEach((k) => {
        if (l[k] !== "" && l[k] < 0)
          throw new Error(L + "values cannot be negative.");
      });
      delete l.n;
    });
    const ch = o.charges || {};
    chg = {
      list: (Array.isArray(ch.list) ? ch.list : [])
        .map((c) => ({
          l: UP(txt_(c.l, 120)).trim(),
          v: String(c.v == null ? "" : c.v)
            .trim()
            .slice(0, 30),
        }))
        .filter((c) => c.l || c.v),
      taxes: String(ch.taxes == null ? "18%" : ch.taxes).trim(),
    };
    piHide_(chg, ch);
    chg.list.forEach((c, k) => {
      if (!c.l)
        throw new Error(
          "Charge " + (k + 1) + ": write what the charge is for.",
        );
    });
    M = piMoneyD_(lines, chg);
  } else if (hasF) {
    lines = src
      .filter((l) => !piIsK_(l) && !piIsD_(l))
      .map((l, i) => {
        const desc = String(l.desc == null ? "" : l.desc)
            .trim()
            .slice(0, 1500),
          prd0 = String(l.product || "").trim(),
          qty = blank_(l.qty) ? 0 : num_(l.qty, "Line " + (i + 1) + " Qty"),
          rate = piBkRate_(l, "Line " + (i + 1) + " ");
        const more = piMore_(l),
          img = piImg1_(l.img) || more.shift() || null;
        const o1 = {
          product: UP(txt_(l.product, 80)),
          desc: desc,
          size: txt_(l.size, 300),
          qty: qty,
          rate: rate,
          img: img,
          blank: !prd0 && !desc && !qty && !rate && !img,
          n: i + 1,
        };
        if (more.length) o1.more = more;
        const bk = piBk_(l);
        if (bk) o1.calc = bk;
        return o1;
      })
      .filter((l) => !l.blank);
    if (!lines.length) throw new Error("Add at least one item.");
    lines.forEach((l) => {
      if (!l.product) throw new Error("Line " + l.n + ": Product is required.");
      if (!(l.qty > 0))
        throw new Error("Line " + l.n + ": Qty must be more than 0.");
      if (l.rate < 0)
        throw new Error("Line " + l.n + ": Rate cannot be negative.");
      delete l.blank;
      delete l.n;
    });
    const ch = o.charges || {};
    chg = {
      cartage: String(ch.cartage || "").trim(),
      installation: String(ch.installation || "").trim(),
      packing: String(ch.packing == null ? "5%" : ch.packing).trim(),
      taxes: String(ch.taxes == null ? "18%" : ch.taxes).trim(),
    };
    piHide_(chg, ch);
    M = piMoney_(lines, chg);
  }
  if (hasK && !kOnly) {
    lines = (
      hasD ? lines : lines.map((l) => Object.assign({ k: "F" }, l))
    ).concat(KL);
    chg.kc = KC;
    M = {
      fur: r2_(M.fur + MK.fur),
      cart: M.cart,
      inst: M.inst,
      pack: M.pack,
      tot: r2_(M.tot + MK.bal),
      tax: r2_(M.tax + MK.tax),
      grand: r2_(M.grand + MK.grand),
    };
  }
  const stWant = PI_STATUS.indexOf(o.status) >= 0 ? o.status : "Draft";
  const mw = hasK ? piMw_(o.mw) : [];
  if (hasK && !mw.length)
    throw new Error(
      "Millworks: tick what it is for - Kitchen, Wardrobe and / or Vanity.",
    );
  const pterm = String(o.payTerm || "")
      .trim()
      .toUpperCase(),
    PT = piPayTerms_();
  if (pterm && PT.length && !PT.some((x) => lc_(x.id) === lc_(pterm)))
    throw new Error(
      "Payment terms " +
        pterm +
        " not found - choose " +
        PT.map((x) => x.id).join(" / ") +
        ".",
    );
  const PV = piPv_(lines, kOnly ? chg : chg.kc || KC, r2_(M.grand - M.tax));
  return locked_(function () {
    const sh = piSheet_(),
      h = hdrs_(sh),
      col = (n) => h.indexOf(n),
      f = INV_CFG.firstDataRow;
    let pi = String(o.pi || "").trim(),
      row = 0,
      was = null;
    if (pi) {
      const n = sh.getLastRow() - f + 1;
      if (n > 0) {
        const v = sh.getRange(f, col("PI No") + 1, n, 1).getDisplayValues();
        for (let i = 0; i < n; i++)
          if (String(v[i][0]).trim() === pi) {
            row = f + i;
            break;
          }
      }
      if (!row) throw new Error("PI " + pi + " no longer exists.");
      was = sh.getRange(row, 1, 1, h.length).getValues()[0];
    } else {
      /* a new PI: the PI No is typed by the user - checked here, inside the lock, so two people cannot take the same number */
      pi = String(o.piNo == null ? "" : o.piNo)
        .trim()
        .toUpperCase()
        .replace(/\s+/g, " ");
      if (!pi)
        throw new Error("PI No is required - type the number of this PI.");
      if (!/^[A-Z0-9][A-Z0-9\/\-._ ]{0,29}$/.test(pi))
        throw new Error(
          "PI No can have letters, numbers and / - . only (up to 30), like 2502 or JI/2526/045.",
        );
      const n = sh.getLastRow() - f + 1,
        K = (x) => String(x).trim().toUpperCase();
      if (
        n > 0 &&
        sh
          .getRange(f, col("PI No") + 1, n, 1)
          .getDisplayValues()
          .some((r) => K(r[0]) === pi)
      )
        throw new Error(
          "PI No " + pi + " is already used - type another number.",
        );
      if (pivRows_(pi).length)
        throw new Error(
          "PI No " +
            pi +
            " was used before (it has old versions) - type another number.",
        );
      row = nextEmptyRow_(sh, "PI No");
      if (row > sh.getMaxRows()) sh.insertRowsAfter(sh.getMaxRows(), 50);
    }
    const out = h.map((x, i) => (was ? was[i] : ""));
    /* Versions: once a PI is Sent to client (or Accepted), the next save keeps that copy in 'PI Versions' and makes v2, v3 ... - unless it is marked as a small fix. */
    const wasSt = was ? String(was[col("Status")] || "") : "",
      wasV = was ? Number(was[col("Version")]) || 1 : 0;
    if (wasSt === "Accepted" && s.m.indexOf("Admin") < 0)
      throw new Error(
        "PI " +
          pi +
          " v" +
          wasV +
          " was accepted by the client (final version) - only an Admin can change it.",
      );
    const newVer =
      !!was &&
      (wasSt === "Sent to client" || wasSt === "Accepted") &&
      !o.sameVer;
    /* Accepted / Cancelled are set only from Sales CRM (Client confirmed / Client cancelled) - the PI team keeps Draft / Sent to client */
    if ((stWant === "Accepted" || stWant === "Cancelled") && stWant !== wasSt)
      throw new Error(
        stWant +
          " is set by the sales person in Sales CRM (Client confirmed / Client cancelled) - choose Draft or Sent to client.",
      );
    const status =
      wasSt === "Accepted" || wasSt === "Cancelled" ? wasSt : stWant;
    if (newVer) pivKeep_(h, was, s.u);
    /* Client ID - automatic: first 4 letters of the sales person + first 3 and last 2 letters of the client name (PRADEEP + JULKA -> PRADJULKA).
       The same client with the same sales person keeps the ID; a different client that makes the same letters gets 2, 3 ... at the end. */
    const L = (v) => String(v).replace(/[^A-Z]/g, ""),
      cn = L(client),
      base =
        L(sales).slice(0, 4) +
          cn.slice(0, 3) +
          (cn.length > 3 ? cn.slice(-2) : "") || "CLIENT";
    let cid =
      was &&
      String(was[col("Sales person")] || "").toUpperCase() === sales &&
      String(was[col("Client")] || "").toUpperCase() === client
        ? String(was[col("Client ID")] || "").trim()
        : "";
    if (!cid || !new RegExp("^" + base + "\\d*$").test(cid)) {
      const n = sh.getLastRow() - f + 1,
        cc = col("Client"),
        ci = col("Client ID"),
        si = col("Sales person"),
        all = n > 0 ? sh.getRange(f, 1, n, h.length).getDisplayValues() : [];
      const same = all.find(
        (r) =>
          String(r[cc]).trim().toUpperCase() === client &&
          String(r[si]).trim().toUpperCase() === sales &&
          new RegExp("^" + base + "\\d*$").test(
            String(r[ci]).trim().toUpperCase(),
          ),
      );
      if (same) cid = String(same[ci]).trim().toUpperCase();
      else {
        const used = {};
        all.forEach((r) => {
          const v = String(r[ci]).trim().toUpperCase();
          if (String(r[cc]).trim().toUpperCase() !== client) used[v] = 1;
        });
        cid = base;
        for (let k = 2; used[cid]; k++) cid = base + k;
      }
    }
    const put = (n, v) => {
      const c = col(n);
      if (c >= 0) out[c] = v;
    };
    put("PI No", pi);
    put("PI Dt", dt);
    put("Client ID", cid);
    put("Title", title);
    put("Client", client);
    put("Site", addr.text);
    put("Site address", addr.text ? JSON.stringify(addr.o) : "");
    put("Country", addr.o.country || "INDIA");
    put("Phone#", txt_(o.phone, 40));
    if (o.inq != null) put("Inquiry ID", txt_(String(o.inq).toUpperCase(), 30));
    put("Sales person", sales);
    put("Status", status);
    put("Items", lines.filter((l) => l.sec == null).length);
    put("PI type", type);
    put(
      "Spec",
      hasD
        ? UP(
            String(o.spec == null ? piDefaults_().doors.spec : o.spec).trim(),
          ).slice(0, 2000)
        : "",
    );
    const DF = piDefaults_(),
      dP = hasK ? DF.kitchen.points : hasD ? DF.doors.points : DF.points,
      dT = hasK ? DF.kitchen.terms : hasD ? DF.doors.terms : DF.terms;
    put("Furniture total", M.fur);
    put("Cartage", M.cart);
    put("Installation", M.inst);
    put("Packing", M.pack);
    put("Total amount", M.tot);
    put("Taxes", M.tax);
    put("Grand total", M.grand);
    put("Millworks", mw.join(", "));
    put("Payment terms", pterm);
    put("Product values", JSON.stringify(PV));
    put("Lines", JSON.stringify(lines));
    put("Charges", JSON.stringify(chg));
    put("Points", String(o.points == null ? dP : o.points).slice(0, 8000));
    put("Terms", String(o.terms == null ? dT : o.terms).slice(0, 12000));
    if (!was) {
      put("Created by", s.u);
      put("Created on", new Date());
    } else put("Updated on", new Date());
    const ver = !was ? 1 : newVer ? wasV + 1 : wasV;
    put("Version", ver);
    put(
      "Change note",
      o.note == null
        ? newVer
          ? ""
          : was
            ? was[col("Change note")] || ""
            : ""
        : txt_(String(o.note).trim(), 500),
    );
    const ti = col("PI No");
    sh.getRange(row, ti + 1).setNumberFormat("@");
    sh.getRange(row, 1, 1, h.length).setValues([out]);
    bust_(["pis"]);
    return {
      pi: pi,
      grand: M.grand,
      money: M,
      created: !was,
      clientId: cid,
      version: ver,
      newVer: newVer,
    };
  });
}
function api_piSave(t, o, rid) {
  return timed_(rid, () => {
    const r = api_piSave_x_(t, o);
    if (o && o.inq && typeof crmPiSaved_ === "function")
      crmPiSaved_(o.inq, r.pi, r.version, ses_(t).u);
    return r;
  });
}
/* ---------- PI versions ----------
 * 'PI Versions' keeps every copy that was sent to the client before it was changed: one row per old version, same columns as the PI.
 * The PI list keeps reading only 'Proforma Invoices' (the current version), so the app does not get slower. */
const PIV_SHEET = "PI Versions",
  PIV_HEAD = ["PI No", "Version", "Kept on", "Kept by"].concat(
    PI_HEAD.filter((x) => x !== "PI No" && x !== "Version"),
  );
function pivSheet_() {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName(PIV_SHEET);
  if (!sh) {
    sh = ss.insertSheet(PIV_SHEET);
    sh.getRange(1, 1, 1, PIV_HEAD.length)
      .setValues([PIV_HEAD])
      .setFontWeight("bold");
    sh.setFrozenRows(1);
    sh.getRange(1, 1, sh.getMaxRows(), 1).setNumberFormat("@");
  }
  return sh;
}
function pivKeep_(h, was, u) {
  const sh = pivSheet_(),
    H = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].map(String),
    miss = PIV_HEAD.filter((x) => H.indexOf(x) < 0);
  if (miss.length) {
    sh.getRange(1, H.length + 1, 1, miss.length)
      .setValues([miss])
      .setFontWeight("bold");
    miss.forEach((x) => H.push(x));
  }
  const row = H.map((n) =>
    n === "Kept on"
      ? new Date()
      : n === "Kept by"
        ? u
        : n === "Version"
          ? Number(was[h.indexOf("Version")]) || 1
          : h.indexOf(n) >= 0
            ? was[h.indexOf(n)]
            : "",
  );
  const r = sh.getLastRow() + 1;
  sh.getRange(r, 1).setNumberFormat("@");
  sh.getRange(r, 1, 1, H.length).setValues([row]);
}
function pivRows_(pi) {
  const sh = SpreadsheetApp.getActive().getSheetByName(PIV_SHEET);
  if (!sh || sh.getLastRow() < 2) return [];
  const v = sh.getRange(1, 1, sh.getLastRow(), sh.getLastColumn()).getValues(),
    H = v[0].map(String),
    ip = H.indexOf("PI No");
  return v
    .slice(1)
    .filter((r) => pi == null || String(r[ip]).trim() === String(pi))
    .map((r) => H.reduce((a, n, i) => ((a[n] = r[i]), a), {}));
}
const pivDt_ = (d) =>
  d instanceof Date
    ? Utilities.formatDate(d, Session.getScriptTimeZone(), "dd-MMM-yyyy HH:mm")
    : String(d || "");
/** All versions of one PI: the kept copies + the current one. */
function api_piVersions(t, pi) {
  access_(t, "pis");
  pi = String(pi || "").trim();
  const T = raw_("pis"),
    i = (n) => T.h.indexOf(n) + 1,
    cur = T.d.find((r) => String(r[i("PI No")]).trim() === pi);
  if (!cur) throw new Error("PI " + pi + " not found.");
  const one = (o, cv) => ({
    v: Number(o["Version"]) || 1,
    on: pivDt_(cv ? o["Updated on"] || o["Created on"] : o["Kept on"]),
    by: cv ? String(o["Created by"] || "") : String(o["Kept by"] || ""),
    status: String(o["Status"] || ""),
    grand: Number(o["Grand total"]) || 0,
    note: String(o["Change note"] || ""),
    dt: pivDt_(o["PI Dt"]).slice(0, 11),
    type: String(o["PI type"] || ""),
    cur: !!cv,
  });
  const co = T.h.reduce((a, n, k) => ((a[n] = cur[k + 1]), a), {});
  const L = pivRows_(pi)
    .map((o) => one(o))
    .concat([one(co, 1)])
    .sort((a, b) => a.v - b.v);
  return { pi: pi, client: String(co["Client"] || ""), list: L };
}
/** One old version, every column - for its PDF. */
function api_piVersionGet(t, pi, v) {
  access_(t, "pis");
  const o = pivRows_(String(pi || "").trim())
    .filter((r) => (Number(r["Version"]) || 1) === Number(v))
    .pop();
  if (!o) throw new Error("Version " + v + " of PI " + pi + " is not kept.");
  Object.keys(o).forEach((k) => {
    if (o[k] instanceof Date)
      o[k] =
        k === "PI Dt"
          ? Utilities.formatDate(
              o[k],
              Session.getScriptTimeZone(),
              "yyyy-MM-dd",
            )
          : pivDt_(o[k]);
  });
  return o;
}
/** Several reference photos per PI line: img = the first photo, more = the extra ones (up to PI_IMG_MAX in all). */
const PI_IMG_MAX = 6;
function piImg1_(m) {
  return m && m.id
    ? {
        id: String(m.id).slice(0, 80),
        name: String(m.name || "image").slice(0, 120),
      }
    : null;
}
function piMore_(l) {
  const a = Array.isArray(l && l.more) ? l.more : [];
  const seen = {};
  if (l && l.img && l.img.id) seen[String(l.img.id)] = 1;
  return a
    .map(piImg1_)
    .filter((m) => m && !seen[m.id] && (seen[m.id] = 1))
    .slice(0, PI_IMG_MAX - 1);
}
/** Reference images: the browser shrinks them first (about 100-300 KB), then they go to the Jaroi Files Drive folder. */
function api_piImgAdd(t, f, rid) {
  return timed_(rid, () => {
    access_(t, "pis");
    const s = ses_(t);
    f = f || {};
    const C = CacheService.getScriptCache(),
      ck = rid ? "pim_" + String(rid).slice(0, 60) : "";
    if (ck) {
      const was = C.get(ck);
      if (was) return JSON.parse(was);
    }
    if (typeof jfSave !== "function")
      throw new Error(
        "JaroiFiles.gs is not in this Apps Script project - add it from the Task Manager (Users > File access).",
      );
    const name = String(f.name || "image.jpg")
        .replace(/[\\/:*?"<>|]/g, "_")
        .trim()
        .slice(0, 120),
      b64 = String(f.data || "");
    if (!/^image\//.test(String(f.mime || "")))
      throw new Error("Reference image must be a picture (JPG / PNG).");
    if (b64.length * 0.75 > 5 * 1024 * 1024)
      throw new Error(name + " is too large (max 5 MB).");
    const r = jfSave(
      "Proforma Invoices",
      Utilities.newBlob(Utilities.base64Decode(b64), String(f.mime), name),
      s.u,
    );
    C.put("pimg_" + r.id, s.u, 21600);
    const out = { id: r.id, name: r.name };
    if (ck) C.put(ck, JSON.stringify(out), 3600);
    return out;
  });
}
function api_piImgGet(t, id) {
  access_(t, "pis");
  const s = ses_(t);
  id = String(id || "");
  const T = raw_("pis"),
    li = T.h.indexOf("Lines") + 1;
  const ok =
    CacheService.getScriptCache().get("pimg_" + id) ||
    T.d.some((r) => String(r[li] || "").indexOf('"' + id + '"') >= 0) ||
    pivRows_().some(
      (r) => String(r["Lines"] || "").indexOf('"' + id + '"') >= 0,
    );
  if (!ok) throw new Error("This image is not part of any proforma invoice.");
  if (typeof jfGet !== "function")
    throw new Error("JaroiFiles.gs is not in this Apps Script project.");
  return jfGet(id, s.u);
}

/* ---------- Kitchen / Wardrobe / Vanity helpers ---------- */
function piKSpec_(x) {
  x = x || {};
  const U = (v, d) =>
    String(v == null ? d : v)
      .toUpperCase()
      .trim()
      .slice(0, 300);
  return {
    carcass: U(x.carcass, PI_K_SPEC.carcass),
    shutters: U(x.shutters, PI_K_SPEC.shutters),
    hardware: U(x.hardware, PI_K_SPEC.hardware),
    pay: U(x.pay, PI_K_SPEC.pay),
  };
}
function piKHwClean_(hw, keepRates) {
  hw = hw || {};
  const one = (a) =>
    (Array.isArray(a) ? a : [])
      .slice(0, 60)
      .map((x) => {
        const q = (Array.isArray(x && x.q) ? x.q : []).slice(0, 4).map((v) => {
          const n = Number(String(v == null ? "" : v).replace(/,/g, ""));
          return String(v == null ? "" : v).trim() === "" ||
            !isFinite(n) ||
            n < 0
            ? ""
            : n;
        });
        while (q.length < 4) q.push("");
        const r = Number(String(x && x.r != null ? x.r : "").replace(/,/g, ""));
        return {
          p: String((x && x.p) || "")
            .toUpperCase()
            .trim()
            .slice(0, 120),
          m: String((x && x.m) || "")
            .toUpperCase()
            .trim()
            .slice(0, 60),
          r:
            String(x && x.r != null ? x.r : "").trim() === "" ||
            !isFinite(r) ||
            r < 0
              ? ""
              : r,
          q: keepRates ? ["", "", "", ""] : q,
        };
      })
      .filter((x) => x.p);
  return { k: one(hw.k), w: one(hw.w) };
}

/* ---------- PDF cover page (first page of every PI PDF) ----------
 * Default = the 'Pure Form Collection' page in PiCover.html (a JPEG, about 300 KB). It is sent only when a PDF is made, so the app does not load slower.
 * An Admin can replace it with another picture (Drive, Jaroi Files) or go back to the default. */
function api_piCover(t) {
  access_(t, "pis");
  const P = PropertiesService.getScriptProperties(),
    id = P.getProperty("PI_COVER_ID");
  if (id && typeof jfGet === "function") {
    try {
      const r = jfGet(id, ses_(t).u);
      return { mime: r.mime || "image/jpeg", data: r.data, custom: true };
    } catch (e) {
      /* falls back to the default */
    }
  }
  let data = "";
  try {
    data = HtmlService.createHtmlOutputFromFile("PiCover")
      .getContent()
      .replace(/[^A-Za-z0-9_=-]/g, "")
      .replace(/-/g, "+")
      .replace(/_/g, "/");
  } catch (e) {
    data = "";
  } // the file is stored URL-safe
  return data ? { mime: "image/jpeg", data: data, custom: false } : null;
}
function api_piCoverSet(t, f) {
  const s = ses_(t);
  if (s.m.indexOf("Admin") < 0)
    throw new Error("Only an Admin can change the PDF cover page.");
  const P = PropertiesService.getScriptProperties();
  if (!f) {
    P.deleteProperty("PI_COVER_ID");
    return { custom: false };
  }
  if (typeof jfSave !== "function")
    throw new Error("JaroiFiles.gs is not in this Apps Script project.");
  if (!/^image\/(jpeg|png)$/.test(String(f.mime || "")))
    throw new Error(
      "Use a JPG or PNG picture of the cover page (A4, portrait).",
    );
  if (String(f.data || "").length * 0.75 > 4 * 1024 * 1024)
    throw new Error("The cover picture is too large (max 4 MB).");
  const r = jfSave(
    "PI Cover",
    Utilities.newBlob(
      Utilities.base64Decode(String(f.data)),
      String(f.mime),
      String(f.name || "cover.jpg").slice(0, 80),
    ),
    s.u,
  );
  P.setProperty("PI_COVER_ID", r.id);
  return { custom: true };
}
