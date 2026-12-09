/**
 * Jaroi web app - server (v2). Keep Inventory_Tools.gs in the same project (reused helpers).
 * Replace the previous web-app file with this one. Users sheet: Username | Salt | Hash | Modules | Active.
 * The spreadsheet is storage only: every calculated column is worked out in the CALCULATION LAYER below.
 */
const WEB = {
  users: "Users",
  ttl: 21600,
  mods: [
    "Sales",
    "Orders",
    "Inventory",
    "Purchase",
    "Production",
    "Accounts",
    "Sites",
    "Admin",
  ],
};

/* Field types: t text, n number, d date, m material id, l:<Lists header>, o:A|B. [header, type, required] */
/* ---------- Admin-managed columns (New Project, and extra Work Order columns) ----------
 * A column = {n: name, t: 't' text | 'n' number | 'd' date | 'o' dropdown, o: 'A|B|C' (dropdown choices), r: 1 = required}.
 * Saved in Script properties (cols_projects / cols_wos); the sheet header is added or removed together with it. */
const COL_TYPES = { t: "Text", n: "Number", d: "Date", o: "Dropdown" };
const PROJ_STATUS =
  "Unexplored|Contacted|To share profile|To be followed|Meeting fixed|Meeting done|Studio visit done|More queries|Quotation submitted|Negotiation|Closed|Not interested";
const PROJ_DEFAULT = [
  {
    n: "Industry vertical",
    t: "o",
    o: "Automobile|Aviation|Builder - Boutique|Builder - High Rise|Corporate|Hospitality|Institutes|Retail",
  },
  { n: "Client Name", t: "t", r: 1 },
  { n: "Phone#", t: "t" },
  {
    n: "Expected Order Closure month",
    t: "o",
    o: "January|February|March|April|May|June|July|August|September|October|November|December",
  },
  { n: "Quotation#", t: "t" },
  { n: "Quotation dt", t: "d" },
  { n: "Status", t: "o", o: PROJ_STATUS, r: 1 },
  { n: "Initial", t: "t" },
];
const PROJ_KEEP = ["Client Name", "Status"]; // the closed-project -> work order link needs these two
const PROJ_AUTO = ["Inquiry ID", "Work Order"]; // filled by the app
const PROJ_BY = "Sales Team Member"; // = the login ID of the person who adds the inquiry (not typed, not changed by later edits)
var COLS_MEMO_ = {};
function colDefs_(key) {
  if (COLS_MEMO_[key]) return COLS_MEMO_[key];
  let v = null;
  try {
    v = JSON.parse(
      PropertiesService.getScriptProperties().getProperty("cols_" + key) ||
        "null",
    );
  } catch (e) {
    v = null;
  }
  if (Array.isArray(v) && key === "projects")
    v = v.filter((c) => c.n !== PROJ_BY);
  return (COLS_MEMO_[key] = Array.isArray(v)
    ? v
    : key === "projects"
      ? PROJ_DEFAULT.slice()
      : []);
}
function colSave_(key, list) {
  PropertiesService.getScriptProperties().setProperty(
    "cols_" + key,
    JSON.stringify(list),
  );
  COLS_MEMO_[key] = list;
}
const colField_ = (c, isAdd) => [
  c.n,
  c.t === "o" ? "o:" + c.o : c.t,
  isAdd && c.r ? 1 : 0,
];
const PROJ_FILES = "Attachments"; // files the sales team attached (shared Jaroi file store: Inventory & Purchase / Inquiries / INQ-...)
function projHead_() {
  return [PROJ_AUTO[0], PROJ_BY].concat(
    colDefs_("projects").map((c) => c.n),
    [PROJ_FILES, PROJ_AUTO[1]],
  );
}
function woHead_() {
  return WO_HEAD.concat(colDefs_("wos").map((c) => c.n));
}
const SH = {
  stock: {
    s: "Stock Summary",
    k: "Material ID",
    m: "Inventory,Purchase,Production",
    t: "Stock",
    g: "Inventory",
  },
  materials: {
    s: "Materials",
    k: "Material ID",
    m: "Inventory",
    t: "Materials",
    g: "Inventory",
    x: ["new"], // x: 'new' = admin tick for the + New button
    add: [
      ["Product", "t", 1],
      ["Finish", "t"],
      ["Thickness", "t"],
      ["Size", "t"],
      ["Brand", "t"],
      ["Code", "t"],
      ["Stage", "u:Stage"],
      ["Unit", "l:Unit"],
      ["Category", "u:Category"],
      [
        "Rule",
        "o:GENERAL|EDGE_BAND|FABRIC|HANDLE|METAL|PU|WOOD|STONE|VENEER|CUSTOM",
        1,
        "GENERAL",
      ],
      ["Active", "o:TRUE|FALSE", 1, "TRUE"],
      ["Rate", "n"],
    ],
    edit: [
      ["Rate", "n"],
      ["Active", "o:TRUE|FALSE", 1],
    ],
  }, // Rate = standard price, used for costing when a material has no purchase rate yet
  opening: {
    s: "Opening & MSL",
    k: "Material ID",
    m: "Inventory",
    t: "Opening & MSL",
    g: "Inventory",
    clearable: 1,
    add: [
      ["Material ID", "m", 1],
      ["Opening Qty (verified)", "n"],
      ["Opening rate", "n"],
      ["MSL", "n"],
      ["Verified by", "t"],
      ["Verified on", "d"],
      ["Remarks", "t"],
    ],
    edit: [
      ["Opening Qty (verified)", "n"],
      ["Opening rate", "n"],
      ["MSL", "n"],
      ["Verified by", "t"],
      ["Verified on", "d"],
      ["Remarks", "t"],
    ],
  }, // Opening rate = value of the stock that was there before the ERP
  receipts: {
    s: "Receipts",
    k: "Receipt Dt",
    m: "Inventory",
    t: "Receipts",
    g: "Inventory",
    get add() {
      return [
        ["Receipt Dt", "d", 1],
        ["JC PO#", "t", rcvRule_() === "always" ? 1 : 0],
        ["Vendor", "v"],
        ["Material ID", "m", 1],
        ["Recd Qty", "n", 1],
        ["Invoice#", "t"],
        ["Rate", "n"],
        ["Godown / location", "t"],
        ["Remarks", "t"],
      ];
    },
    by: "Received by",
  }, // Rate = invoice rate (optional; blank = the PO rate)
  issues: {
    s: "Issues",
    k: "Issue Dt",
    m: "Inventory",
    t: "Issues",
    g: "Inventory",
    add: [
      ["Issue Dt", "d", 1],
      ["WO#", "t", 1],
      ["Material ID", "m", 1],
      ["Issue Qty", "n", 1],
      ["Issue Slip/Challan#", "t"],
      ["Issued to", "t"],
      ["Remarks", "t"],
    ],
    by: "Issued by",
  },
  allocations: {
    s: "Allocations",
    k: "Alloc Dt",
    m: "Inventory,Production",
    t: "Allocations",
    g: "Inventory",
    add: [
      ["Alloc Dt", "d", 1],
      ["WO#", "t"],
      ["Material ID", "m", 1],
      ["Allocated Qty", "n", 1],
      ["Allocation status", "l:Allocation status"],
      ["Allocated by", "t"],
      ["Remarks", "t"],
    ],
  },
  adjustments: {
    s: "Adjustments",
    k: "Adj Dt",
    m: "Inventory",
    t: "Adjustments",
    g: "Inventory",
    add: [
      ["Adj Dt", "d", 1],
      ["WO#", "t"],
      ["Material ID", "m", 1],
      ["Type", "l:Adjustment type", 1],
      ["Signed Qty (+ / -)", "n", 1],
      ["Reason", "t"],
      ["Requested by", "t"],
      ["Approved by", "t"],
    ],
  },
  requirements: {
    s: "Requirements",
    k: "Req Dt",
    m: "Purchase,Inventory,Production",
    t: "Requirements",
    g: "Purchase",
    add: [
      ["Req Dt", "d", 1],
      ["Material ID", "m", 1],
      ["Required Qty", "n", 1],
      ["Required by(Date)", "d"],
      ["Reason", "l:Reason"],
      ["WO#", "t"],
      ["Requested by", "t"],
      ["Remarks", "t"],
    ],
  },
  pos: {
    s: "Purchase Orders",
    k: "Req ID",
    m: "Purchase",
    t: "Purchase Orders",
    g: "Purchase",
    edit: [
      ["Vendor", "v", 1],
      ["Vendor PI#", "t"],
      ["JC PO#", "t", 1],
      ["JC PO Dt", "d", 1],
      ["Ordered Qty", "n", 1],
      ["Rate", "n", 1],
      ["Exp material arrival date", "d"],
      ["Purchase action", "l:Purchase action"],
      ["Purchase remarks", "t"],
    ],
  },
  openpos: {
    s: "Open POs",
    k: "JC PO#",
    m: "Purchase,Inventory",
    t: "Open POs",
    g: "Purchase",
  },
  vendors: {
    s: "Vendor Master",
    k: "Vendor Name",
    m: "Purchase",
    t: "Vendors",
    g: "Purchase",
    add: [
      ["Vendor Name", "t", 1],
      ["Contact person", "t"],
      ["Phone", "t"],
      ["Phone 2", "t"],
      ["Material", "t"],
      ["Email", "t"],
      ["GST No.", "t"],
      ["Address", "t"],
      ["Payment terms", "t"],
      ["Usual lead time (days)", "n"],
      ["Active", "o:Yes|No"],
    ],
  },
  // Sales CRM (CRM.gs): leads, pipeline, follow-ups, targets. Each lead is a row of New Projects, so it replaces the Projects screen.
  crm: {
    s: "New Projects",
    k: "Inquiry ID",
    m: "Sales",
    t: "Sales CRM",
    g: "Sales",
    x: ["all", "assign", "targets"],
  },
  // New Project (sales inquiries -> projects). Same columns and dropdowns as the "Prospect Sales Tracker" Inquiry Tracker.
  projects: {
    s: "New Projects",
    k: "Client Name",
    m: "Sales",
    t: "Projects",
    g: "Sales",
    clearable: 1,
    by: "Sales Team Member",
    get add() {
      return colDefs_("projects").map((c) => colField_(c, 1));
    },
    get edit() {
      return colDefs_("projects").map((c) => colField_(c, 0));
    },
  },
  pis: {
    s: "Proforma Invoices",
    k: "PI No",
    m: "Sales",
    t: "Proforma Invoice",
    g: "Sales",
  }, // made in its own form (api_piSave); PDF in the browser
  wos: {
    s: "Work Orders",
    k: "WO No",
    m: "Orders",
    t: "Work Orders",
    g: "Orders",
    off: 1,
  }, // screen removed (Dec 2026): projects are made by Accounts (advance -> Project No); the tab stays for Design / BOM / Production   // own sidebar section 'New Work Order' and its own access tick   // created in its own form (api_woSave), pushed to the Production ERP's WO Master
  prod: {
    s: "Production Information",
    k: "Material ID",
    m: "Production",
    t: "BOM",
    g: "Production",
    act: 1,
    x: ["new", "edit", "avail"], // x = extra admin ticks: New WO, Edit WO, see Available Qty       // g = internal permission id (kept so saved access still works); t = the name people see
    add: [
      ["WO#", "t", 1],
      ["Project No", "t"],
      ["WO Dt", "d"],
      ["PDD Shutter", "t"],
      ["Material ID", "m", 1],
      ["Order Qty", "n", 1],
    ],
  },
  // Accounts: client payment tracking per WO (was one Excel tab per project). Made in their own forms (api_accSave, api_paySave).
  accounts: {
    s: "Client Accounts",
    k: "WO No",
    m: "Accounts",
    t: "Client Accounts",
    g: "Accounts",
  },
  payments: {
    s: "Client Payments",
    k: "Payment ID",
    m: "Accounts",
    t: "Payments",
    g: "Accounts",
    x: ["edit"],
  },
  sites: {
    s: "Sites",
    k: "Site ID",
    m: "Sites",
    t: "Sites",
    g: "Sites",
    edit: [["Remarks", "t"]],
  }, // Sites.gs: site lifecycle start -> handover
  snags: {
    s: "Snags",
    k: "Snag ID",
    m: "Sites",
    t: "Snags",
    g: "Sites",
    edit: [["Remarks", "t"]],
  }, //   every snag: department, person, days, visits, cost
  svisits: {
    s: "Site Visits",
    k: "Visit ID",
    m: "Sites",
    t: "Site Visits",
    g: "Sites",
    edit: [["Remarks", "t"]],
  },
  sexp: {
    s: "Site Expenses",
    k: "Expense ID",
    m: "Sites",
    t: "Site Expenses",
    g: "Sites",
    edit: [["Remarks", "t"]],
  },
  inward: {
    s: "Receipts",
    k: "Receipt Dt",
    m: "Accounts",
    t: "Material Inward",
    g: "Accounts",
    view: 1,
  },
  bills: {
    s: "Purchase Bills",
    k: "Voucher No",
    m: "Accounts",
    t: "Purchase Bills",
    g: "Accounts",
    x: ["edit", "pay", "terms"],
  }, // Bills.gs: vendor bills like a Tally purchase voucher. x edit = correct any bill, pay = record payments, terms = set vendor payment terms   // Inward.gs: received materials for accounts (invoice first) + rates + inventory value   // x 'edit' = may correct a saved payment
  // Material Requisition: extra material after the BOM (Requisition.gs). x ticks: new = raise, approve = approve / reject, issue = issue from stock
  mreqs: {
    s: "Material Requisitions",
    k: "MR No",
    m: "Production,Inventory",
    t: "Requisition",
    g: "Production",
    x: ["new", "approve", "issue"],
  },
  // Client order tracking (Portal.gs): clients see their stages + payments at <link>?client. x 'edit' = may update stages / notes
  ctrack: {
    s: "Client Tracking",
    k: "WO No",
    m: "Accounts",
    t: "Client Tracking",
    g: "Accounts",
    x: ["edit"],
  },
};

/* ---------- release info ----------
 * When you deploy a new version, people who still have the old page open get a "New version - Refresh" bar,
 * and everyone sees these notes once after refreshing. Any change to index.html is detected automatically;
 * for a Code.gs-only change, bump `v`. Edit the notes in plain words for your team. */
const APP_RELEASE = {
  v: "2026.12.09.02",
  notes: [
    "Project No (2026-J250) and WO No are now separate: a project gets its WO No automatically when its BOM is published, and the WO No then shows in BOM, Client Accounts, Sales CRM and the design task.",
    "Live updates every few seconds: a PI request from Sales CRM reaches the PI team, and a PI confirmed by the client reaches Client Accounts (red count) without refreshing.",
    "BOM is published only when the client has nothing due now in Client Accounts - otherwise it says how much is due and the sales person is told.",
    "New bell (top right): sales people see their clients with payment due now, and BOMs waiting for a payment.",
    'PI: "Kitchen / Wardrobe / Vanity" is now Millworks - tick Kitchen, Wardrobe and / or Vanity. Pick the payment terms (from Client Accounts) on the PI.',
    "PI status Accepted / Cancelled now comes only from Sales CRM (Client confirmed / Client cancelled). New Project No format: 2026-J250.",
    "Deals marked Won without a PI now go to the PI team first; Accounts get them after the client confirms the PI, with products, values and terms filled in. Advance can be a part payment.",
    "Faster saves for everyone: a save now updates only its own row in the shared cache (the whole sheet is no longer read again), and big screens get back just the saved row.",
    "You stay signed in on this device until you press Sign out.",
    "Client Accounts: Write off - money that will never come is left out of Balance, Due now, Outstanding, ageing and the dashboard.",
    'Purchase: "JC PO# 07 was not found" when sending a PO is fixed.',
    'Deal flow: in a lead, tick "Make a PI" (once the client is contacted). The PI team sees it on the Proforma Invoice screen (red count), makes the PI and it comes back to sales. Sent to client -> client wants changes (sales writes them) -> PI team makes v2, v3 ... -> client confirmed = Won.',
    'Won deals go to Accounts (Client Accounts > "Won - confirm advance"). When accounts confirm the advance, the Project No (JR-2026-250 ...) is issued, the client account and the advance payment are made, and the design task goes to the Design lead in the Task Manager.',
    "The Work Orders screen is removed - projects now start from Accounts with their Project No.",
    "Sales CRM: a deal closed from the old Status column now counts in the month it was won.",
    "Sales CRM: dashboard, Kanban pipeline, leads, follow-ups with call / WhatsApp, targets and forecast. Every inquiry is a lead (same New Projects sheet), Won leads reach Work Orders as before, PIs made from a lead move it to quotation. The old Projects screen is hidden (Admin can show it again in CRM settings).",
    "Users > Edit access is now a table: for every screen tick Open, Create, Edit, Delete and its extra buttons. Old users keep what they had until you save their access again.",
    "PI No is typed by you on a new PI (checked so it is never used twice). Client ID is no longer shown on the PI form, list or PDF.",
    "Calmer waiting: the button you click shows a spinner, a soft progress line runs at the top, and after a few seconds a small note says it is still working (and when Google is busy, that it is trying again) - no need to click twice.",
    "PI versions: once a PI is Sent to client, the next change keeps that copy (v1) and saves v2, v3 ... until the client accepts. Click the v2 badge in the list to see every version and download its PDF.",
    "PI: Furniture, Doors and Kitchen / Wardrobe / Vanity can all be ticked together on one PI - each keeps its own charges, the PDF shows each section plus a project summary.",
    "Pending by K and P: separate PDFs - Due now, Outstanding, or Both.",
    "Accounts dashboard > Pending by K and P: Download PDF for management (Outstanding and Due now, K / P totals and client-wise).",
    "Accounts dashboard: On hold (token) follows the chosen period (This month, Last month ...) - token received in that period, with the total held shown below.",
    "Client tracking page: no K / P - payments made in different parts on the same day show as one payment.",
    "Fix: column filter box always fits on the screen (search, Select all and OK never cut off) - on every screen.",
    "Purchase Bills: vendor box searches like the Purchase Order one; Accounts can set each vendor's payment terms (days) from Purchase Bills > Vendor terms (tick Purchase Bills > terms in Users).",
    "New: Purchase Bills - Admin > Bill settings: Total only (just the bill amount and the GST inside it) or Item lines like Tally; JC PO# box on / off.",
    "New: Purchase Bills - every bill is booked in K or P; screen, top cards and reports show how much was bought in K and in P (month-wise and vendor-wise).",
    "New: Accounts > Purchase Bills - vendor bills entered like a Tally purchase voucher: line-wise GST (CGST + SGST or IGST from the GSTIN), fill from materials received, bill copy, payments, overdue, vendor ledger, GST and HSN summary with Excel.",
    "Fix: Client accounts top bar now uses the same rules as the dashboard (on-hold accounts shown apart, over-paid accounts count 0 outstanding), and K + P always add up to Outstanding.",
    "New: Accounts dashboard - click Outstanding or Due now to see the pending amount split into K and P, total and client-wise.",
    "New: Client accounts can be put On hold (token received, client not confirmed) - kept, but left out of Due now, Outstanding and the dashboard totals; the dashboard lists token money apart.",
    'New: Receipts show "Reserved for WO" (4th column) - which WO the received material was reserved for, with qty, status, Alloc ID, date and who reserved it.',
    "Fix: PI PDF of a Furniture + Doors PI left out the furniture items and their amount - every item and the right total now print.",
    "Fix: PI PDF loads every reference photo (4 at a time, retried) - none are skipped; a photo that still fails is named in a message and marked in the PDF. Long sizes wrap.",
    'New: Client accounts import reads the ageing Excel (all tab layouts) - Julka style "K 70% / P 30% incl. 18% GST", fixed K or P amounts, changes such as "Wardrobe cancel", payer names. Every tab is checked to the rupee before saving.',
    "New: Raise many requirements in one go (Requirements > Raise many, or from the New Requirements form).",
    "New: PI for Kitchen / Wardrobe / Vanity (K+W+V estimate) with Annexure 1 hardware page; cover page on every PI PDF; site address optional; extra photos print big.",
    "New module: Sites - site lifecycle, snags (auto Snag ID, department, responsible person, days pending, visits, cost), site visits, site expenses, Site 360 view and performance reports with Excel / PDF.",
    "New: a material that is already in Materials (every column the same) cannot be added again. Admin > Materials > Duplicates removes the copies already there.",
    "New: the material search list has pages (First / Prev / Next / Last, PgUp / PgDn) - turning a page is instant.",
    "New: reserved (allocated) stock can be issued to its WO - Issue button on Allocations, Load reserved in Issue many. New Accounts screen Material Inward (invoice first) with Rates and inventory value.",
    "New: PI lines can have up to 6 photos - click + Photo under the image. The PDF shows them in a neat grid.",
    "New: Cancel PO - Purchase can cancel a whole PO or some lines (red Cancel button next to the JC PO#). The amount comes off automatically; part-received lines are short-closed.",
    "New: Requisition (under BOM) - extra material after the BOM: production raises, manager approves, inventory issues, management dashboard.",
    "Every module now lives in its own files (Sales, Work Orders, BOM, Production, Purchase, Inventory, Accounts, WhatsApp).",
    'Receipts: new "Against WO" column shows how each receipt is shared between WOs on the same PO (e.g. WO 3101: 7, WO 3102: 7) - same numbers as Requirements.',
    "A new version now always rebuilds the screens (they were kept for up to 6 hours from the old version).",
    "Requirements / Purchase Orders: when one PO has the same material for different WOs, the received qty is now shared between those lines (reserved WO first, then oldest line first) instead of showing the full qty on every line.",
    "PI: choose one or more products (Furniture, Doors) - both can go on one PI and one PDF. Doors PI has the doors estimate columns - Unit No., Height, Width, Door area, Frame area, Door and Frame rate, Qty - with sections, charges (amount, %, 3000/door) and the Please note list by default.",
    "Dashboard: management charts with a date range - purchase vs received by month, top vendors, inventory by category, stock health and PO status.",
    "Issues: Admin chooses the WO# rule - any WO# (old work orders made before the ERP) or only WOs in BOM / Work Orders. WO# is always required.",
    "Receipts: picking a JC PO# no longer fills the materials unless the Admin switches it on (JC PO# rule). Vendor is taken from the PO and is read-only for everyone except the Admin.",
    "Receipts: pick the JC PO# from a list of open POs (filtered by the material you chose; filled automatically when only one PO has it). New Vendor column, filled from the PO.",
    "Edit rows on Receipts, Issues, Allocations, Adjustments, Requirements and Vendors (Admin gives the Edit tick in Users). Open POs shows a red count of POs still to be received.",
    "Proforma Invoice: Title (Mr./Mrs./M/s. ...), Sales person list (Admin), full site address like Amazon, Product + Description per item, Client ID = sales person + client letters. Charge percentages no longer print on the PDF.",
    "Purchase Orders: Rate is required on every line when ordering. Issues: WO# is required and must be a known work order.",
    "BOM: tick lines from any WOs and click Raise requirement - one request, one requirement per WO line (e.g. 3421 laminate 4, 3456 laminate 6). Every table now has Google-Sheets-style column filters.",
    "Proforma Invoice: add a reference image from a web link, and crop / resize any image before it is saved. Bank details are in CAPS and only an Admin can change them.",
    "Proforma Invoice PDF now shows the company bank details and the amount in words.",
    "New in Sales: Proforma Invoice. Make a PI with items, reference images, cartage / installation / packing / taxes and the Jaroi terms, then download it as a PDF in the Jaroi estimate layout.",
    "Design split by product: when the design lead splits a WO into product parts in the Task Manager, the Design column shows each part (who has it, approved or not) and the WO goes to BOM only when every part has its final approval. Final drawing lists each product's drawing.",
    "Amounts: Purchase Orders show Amount (Ordered Qty x Rate; a cancelled line is 0, a short-closed line counts only what was received), Receipts show Rate and Amount (rate from its own PO line), Stock shows Stock value. The total of the rows on screen shows above each table, and the dashboard shows Inventory, Purchase and Received value.",
    "Material picker is instant now: search by any Materials column (ID, product, brand, size, finish...), use Up/Down and Enter, and see every detail of the highlighted material before you pick it. Works in every form, Issue many and Receive many.",
    "Admin can delete rows (one, many or all) on every screen, including Projects, Work Orders and Purchase Orders. Receipts: the JC PO# is needed only when the material was ordered on a PO, and then it must be that same PO (Admin can change this rule on the Receipts screen).",
    "Receive many: reserve what arrives for a WO in the same step (it becomes an Open allocation, so it is kept aside from Available stock).",
    "Inventory: Issue many (one Issue Slip / Challan # for many materials) and Receive many (one PO for many materials, filled from the PO). New Project: attach files - accounts see them on the work order. Work orders show Inquiry ID, Sales person, Quotation and Phone in their own columns.",
    "Work Orders: the WO No is given by accounts after the BOM is published (until then the order goes by its Project No). Only then does it go to Production and Inventory.",
    "Work Orders: the design task goes to the Design lead only after accounts fill the Project No (until then: Waiting for Project No).",
    "Work Orders: accounts statuses (Payment not received / Payment received / Project no issued - chosen by itself when a Project No is entered), Amount and Discount per product, miscellaneous charges (Installation, Cartage, Packing, Taxes), Special discount and Grand total.",
    "New Project: a Closed inquiry now goes to Work Orders (red count) - open it there and the work order is filled in from the inquiry. Admin can add or delete columns (Columns button) in New Project and Work Orders.",
    "New Project: track every sales inquiry (client, category, value, quotation, follow-ups, status) - a Project# is given automatically when the Status is Closed.",
    "Design KPI rule: a work order reaches the BOM team only after its final drawing is approved in the Task Manager (Approved (final) in Design KPI). The approved drawing is shown on the BOM screen and in Work Orders.",
    "Design stage: a new work order first creates a Design task in the Task Manager for the Design lead. When the task is Done, the WO goes to the BOM team (Admin can Skip design for orders that need none).",
    "Work orders now go to Production only after their BOM is published: New Work Order -> BOM team (Waiting for BOM) -> Publish BOM -> Production gets the WO and its BOM together.",
    "Delete now removes the row completely - no blank rows are left, and new entries always go at the end.",
    "New look for messages (bottom right), an eye button to show your password, and a count on BOM for new work orders.",
    "Faster BOM actions (Issue, Raise Requirement, Hold) and faster saving and screen loading for everyone.",
    "New Work Orders module: create a WO with its products once - it goes to Production planning and to BOM automatically.",
    "Costing: BOM shows Rate and Amount per material (latest purchase rate, else the standard rate in Materials); Work Orders show the material cost per WO.",
    "BOM and Purchase now show each WO from the Production ERP: pick the WO# from Production, see its stage and dispatch date.",
    "More reliable saving: if the connection drops while saving, the entry is never saved twice.",
    "Faster: screens stay ready overnight, login no longer downloads all materials every time, and saving refreshes the screen in the same step.",
    "Purchase Orders: the PO PDF can now go to the vendor on WhatsApp automatically (once the WhatsApp API is set up).",
    "Purchase Orders: see the WO# of every line, order several lines of a WO from one vendor in one go, and send the vendor a Purchase Order PDF on WhatsApp / email.",
    'BOM: inventory sees a "Waiting for inventory" strip with every new WO (NEW tag until opened), and gets an alert with an Open button when production publishes one.',
    "Faster saving and loading: the spreadsheet no longer recalculates thousands of formulas - the app works out stock, purchase status and checks itself.",
    "Stock and Open POs screens are calculated live by the app (same columns, same numbers).",
    "A requirement that purchase has already ordered can no longer be deleted by mistake - ask purchase to cancel it.",
    "Save and screen-loading times are now recorded so slow spots can be found and fixed.",
    "Built for teamwork: 8+ people can save at the same time - if the server is busy, saving retries by itself.",
    "You see other people's changes automatically within about 30 seconds - no need to refresh.",
    "If two people edit the same row, the second person is warned instead of silently overwriting the first.",
    "Forms close instantly - saving now happens in the background on every screen.",
    "Keyboard shortcuts - press ? to see them all (Alt+N new, Ctrl+Enter save, / search).",
    "Sidebar can be collapsed, and every screen has its own icon.",
    "Dates look the same for everyone (04-Nov-2026) and always follow India time.",
    "BOM: Issue asks for Challan # and Issued to; Raise Requirement asks for the Required by date.",
    "Dashboard shows BOM progress WO by WO.",
    "Every pop-up has a close (x) button - Esc works too.",
    "New materials can be used in BOM straight away.",
  ],
};
/** index.html + one screen file per module (<Module>UI.html - Apps Script needs names different from the .gs files).
 *  If one is missing or broken, the rest of the app still opens, and the page says which file is missing. */
const PAGE_MODULES = [
  "CRM",
  "WorkOrders",
  "Inventory",
  "Purchase",
  "BOM",
  "Sales",
  "Accounts",
  "Links",
  "Requisition",
  "Portal",
  "Inward",
  "Sites",
  "Bills",
]; // one screen file per module: <name>UI
function modFile_(m) {
  // accepts SalesUI (normal), SalesUI.html (typed with extension) or Sales (old name)
  for (const n of [m + "UI", m + "UI.html", m + "ui", m]) {
    try {
      return { n: n, c: HtmlService.createHtmlOutputFromFile(n).getContent() };
    } catch (e) {}
  }
  return null;
}
/** Problems a screen file can have before it even runs: wrong content pasted, or a typing mistake in its code. '' = fine. */
function modProblem_(c, deep) {
  if (!/<script[\s>]/i.test(c))
    return /^\s*(function|const|var|let|\/\*)/.test(c)
      ? "it holds server (.gs) code, not the screen file - paste the ...UI.html file into it"
      : "it has no <script> - the wrong content was pasted";
  if (!deep) return "";
  const js = [];
  c.replace(/<script[^>]*>([\s\S]*?)<\/script>/gi, (a, b) => {
    js.push(b);
    return a;
  });
  for (let i = 0; i < js.length; i++) {
    try {
      new Function(js[i]);
    } catch (e) {
      return "code error: " + e.message;
    }
  }
  return "";
}
function page_() {
  const html = HtmlService.createHtmlOutputFromFile("index").getContent(),
    st = {},
    bad = {};
  const mods = PAGE_MODULES.map((m) => {
    const f = modFile_(m);
    st[m] = f ? f.n : "";
    if (!f) return "<!-- " + m + "UI.html not found -->";
    const p = modProblem_(f.c, false);
    if (p) {
      bad[m] = p;
      return "<!-- " + m + "UI.html skipped: " + p.replace(/--/g, "-") + " -->";
    }
    return "<script>window.__MODAT=" + JSON.stringify(m) + ";</script>\n" + f.c;
  }); // __MODAT: a load error from here on belongs to this file
  const block =
    "<script>window.MODFILES=" +
    JSON.stringify(st) +
    ";window.MODBAD=" +
    JSON.stringify(bad) +
    ";</script>\n" +
    mods.join("\n") +
    '\n<script>window.__MODAT="";</script>';
  if (html.indexOf("<!--MODULES-->") >= 0)
    return html.replace("<!--MODULES-->", block);
  const k = html.lastIndexOf("</body>"); // placeholder lost: still add the modules at the end of the page
  return k >= 0 ? html.slice(0, k) + block + html.slice(k) : html + block;
}
/** Run this from the Apps Script editor (select checkModules > Run): every screen file found + a code check of each. */
function checkModules() {
  const out = PAGE_MODULES.map((m) => {
    const f = modFile_(m);
    if (!f) return m + ": NOT FOUND - create an HTML file named " + m + "UI";
    const p = modProblem_(f.c, true);
    return (
      m +
      ": " +
      (p
        ? "PROBLEM in " + f.n + " - " + p
        : "OK (" + f.n + ", " + f.c.length + " chars)")
    );
  });
  out.push(
    "index placeholder <!--MODULES-->: " +
      (HtmlService.createHtmlOutputFromFile("index")
        .getContent()
        .indexOf("<!--MODULES-->") >= 0
        ? "OK"
        : "missing (modules are added at the end instead)"),
  );
  Logger.log(out.join("\n"));
  return out;
}
function build_(html) {
  html = html || page_();
  return Utilities.base64EncodeWebSafe(
    Utilities.computeDigest(
      Utilities.DigestAlgorithm.MD5,
      html + "|" + APP_RELEASE.v,
    ),
  ).slice(0, 12);
}
function doGet(e) {
  if (
    e &&
    e.parameter &&
    "client" in e.parameter &&
    typeof portalPage_ === "function"
  )
    return portalPage_(); // client order tracking (Portal.gs)
  const html = page_(),
    out = HtmlService.createHtmlOutput(
      html.replace("__JAROI_BUILD__", build_(html)),
    );
  return out
    .setTitle("Jaroi ERP")
    .addMetaTag(
      "viewport",
      "width=device-width, initial-scale=1, viewport-fit=cover",
    )
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL); // lets the phone app (the Netlify page) show the web app inside it
}
/** Tiny, no-login check the page makes every few minutes: has a newer version been deployed? */
function api_version() {
  let url = "";
  try {
    url = ScriptApp.getService().getUrl();
  } catch (e) {
    /* ignore */
  }
  return {
    build: build_(),
    v: APP_RELEASE.v,
    notes: APP_RELEASE.notes,
    url: url,
  };
}

/* ---------- users & sessions ---------- */
/* ---------- security helpers ----------
 * IMPORTANT: every function whose name does NOT end with "_" can be called from any visitor's browser
 * (google.script.run). So only api_* functions (which check the session) and the owner-only functions below stay public. */
function ownerOnly_() {
  // passes only when the person running is the account that owns the script (editor / menu), never a web visitor
  const e = Session.getEffectiveUser().getEmail(),
    a = Session.getActiveUser().getEmail();
  if (!e || a !== e) throw new Error("Not allowed.");
}
const PW_ITER = 2000;
function hashLegacy_(salt, pw) {
  return Utilities.base64Encode(
    Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, salt + ":" + pw),
  );
}
function hash2_(salt, pw) {
  // salted, iterated HMAC-SHA256 (slows down offline guessing if the sheet is ever copied)
  const key = Utilities.newBlob(String(salt) + String(pw)).getBytes();
  let d = Utilities.computeHmacSha256Signature(
    Utilities.newBlob(String(pw)).getBytes(),
    Utilities.newBlob(String(salt)).getBytes(),
  );
  for (let i = 0; i < PW_ITER; i++)
    d = Utilities.computeHmacSha256Signature(d, key);
  return "v2$" + PW_ITER + "$" + Utilities.base64Encode(d);
}
function same_(a, b) {
  a = String(a);
  b = String(b);
  let r = a.length ^ b.length;
  for (let i = 0; i < Math.max(a.length, b.length); i++)
    r |= (a.charCodeAt(i) || 0) ^ (b.charCodeAt(i) || 0);
  return r === 0;
}
function pwOk_(stored, salt, pw) {
  stored = String(stored);
  pw = String(pw == null ? "" : pw);
  if (pw.length > 200) return false;
  return stored.indexOf("v2$") === 0
    ? same_(stored, hash2_(salt, pw))
    : same_(stored, hashLegacy_(salt, pw));
}
function checkPw_(pw, user) {
  pw = String(pw || "");
  if (pw.length < 8 || pw.length > 100)
    throw new Error("Password must be 8 to 100 characters.");
  if (user && pw.toLowerCase() === String(user).toLowerCase())
    throw new Error("Password cannot be the same as the username.");
}
function randomPw_() {
  const c = "ABCDEFGHJKLMNPQRSTUVWXYZabcdefghijkmnopqrstuvwxyz23456789",
    b = (Utilities.getUuid() + Utilities.getUuid()).replace(/-/g, "");
  let s = "";
  for (let i = 0; i < 14; i++)
    s += c[parseInt(b.substr(i * 2, 2), 16) % c.length];
  return s + "x7";
}
/* ---------- dashboards: which user sees which dashboard / tab (Admin > Users > Dashboard access) ----------
 * Script property DASH_ACC = { def: [keys for users not listed], u: { username: [keys] } }. Not set yet = everyone sees every
 * dashboard their screens allow (as before). Admin always sees all. Checked on the server too, not only hidden in the menu. */
const DASH_KEYS = [
  ["home", "Dashboard", "Overview"],
  ["mgmt", "Dashboard", "Management overview"],
  ["acc", "Client Accounts", "Dashboard"],
  ["mr", "Requisition", "Dashboard"],
  ["mrlog", "Requisition", "Issue log"],
];
function dashCfg_() {
  if ("dashCfg" in MEMO_) return MEMO_.dashCfg;
  let c = null;
  try {
    const v = PropertiesService.getScriptProperties().getProperty("DASH_ACC");
    c = v ? JSON.parse(v) : null;
  } catch (e) {
    c = null;
  }
  return (MEMO_.dashCfg = c && typeof c === "object" ? c : null);
}
function dashOk_(s, k) {
  if (!s || !s.m || s.m.indexOf("Admin") >= 0) return true;
  const c = dashCfg_();
  if (!c) return true;
  const l = c.u && c.u[String(s.u).toLowerCase()];
  return (
    (Array.isArray(l) ? l : Array.isArray(c.def) ? c.def : []).indexOf(k) >= 0
  );
}
function dashList_(s) {
  return DASH_KEYS.map((x) => x[0]).filter((k) => dashOk_(s, k));
}
/** Admin: read (cfg omitted) or save the dashboard access. */
function api_dashAccess(t, cfg) {
  admin_(t);
  const keys = DASH_KEYS.map((x) => x[0]),
    clean = (a) =>
      (Array.isArray(a) ? a : []).filter(
        (k, i, A) => keys.indexOf(k) >= 0 && A.indexOf(k) === i,
      );
  const users = usersSheet_()
    .getDataRange()
    .getValues()
    .slice(1)
    .filter((r) => r[0])
    .map((r) => ({
      u: String(r[0]),
      mods: String(r[3] || ""),
      active: String(r[4] || "").toLowerCase() !== "no",
      admin:
        String(r[3] || "")
          .split(",")
          .map((x) => x.trim())
          .indexOf("Admin") >= 0,
    }));
  if (cfg != null) {
    if (cfg === "reset")
      PropertiesService.getScriptProperties().deleteProperty("DASH_ACC");
    else {
      const u = {};
      Object.keys(cfg.u || {}).forEach((n) => {
        if (users.some((x) => x.u.toLowerCase() === String(n).toLowerCase()))
          u[String(n).toLowerCase()] = clean(cfg.u[n]);
      });
      PropertiesService.getScriptProperties().setProperty(
        "DASH_ACC",
        JSON.stringify({ def: clean(cfg.def), u: u }),
      );
    }
    MEMO_ = {};
    try {
      CacheService.getScriptCache().put("v_dash", String(Date.now()), 21600);
    } catch (e) {
      /* ignore */
    }
  }
  return { keys: DASH_KEYS, cfg: dashCfg_(), users: users };
}
/** Admin rule (Requisition screen): every issue goes through Requisition. Blocks Issues + New / Issue many and Issue on BOM lines. */
function issViaMr_() {
  if ("issMr" in MEMO_) return MEMO_.issMr;
  let v = false;
  try {
    v =
      PropertiesService.getScriptProperties().getProperty("ISS_VIA_MR") === "1";
  } catch (e) {
    v = false;
  }
  return (MEMO_.issMr = v);
}
const ISS_MR_MSG =
  "Material is issued only through Requisition (Admin rule). Ask production to raise a requisition, then issue it from the Requisition screen.";
function validTokens_(mods) {
  const ok = [
      "Admin",
      "P2",
      "Sales",
      "Orders",
      "Inventory",
      "Purchase",
      "Production",
      "Accounts",
      "Sites",
    ],
    list = String(mods || "")
      .split(",")
      .map((x) => x.trim())
      .filter(Boolean);
  list.forEach((t) => {
    if (ok.indexOf(t) >= 0) return;
    const p = t.split("."),
      d = SH[p[1]];
    if (
      !d ||
      d.g !== p[0] ||
      p.length > 3 ||
      (p.length === 3 &&
        ["action", "delete", "edit", "new"].concat(d.x || []).indexOf(p[2]) <
          0 &&
        !(p[1] === "prod" && /^col:[^,]{1,60}$/.test(p[2])))
    )
      throw new Error("Unknown access item: " + t);
  });
  return list.join(",");
}

/* ---------- users & sessions ---------- */
function setupWebApp() {
  // run ONCE from the script editor; creates the first admin with a random one-time password
  ownerOnly_();
  const sh = SpreadsheetApp.getActive().getSheetByName(WEB.users);
  if (sh && sh.getLastRow() > 1)
    throw new Error(
      "Already set up. To reset the admin password run resetAdminPassword().",
    );
  const pw = randomPw_();
  addUser_("admin", pw, "Admin", "Yes");
  Logger.log(
    "First login -> username: admin   password: " +
      pw +
      "   (change it right after logging in)",
  );
}
function resetAdminPassword() {
  // owner only: sets a new random password for "admin" (also re-enables it)
  ownerOnly_();
  const pw = randomPw_();
  addUser_("admin", pw, "Admin", "Yes");
  Logger.log("New admin password: " + pw);
}
function addUserFromEditor(user, pw, modules, active) {
  ownerOnly_();
  addUser_(user, pw, modules, active);
}

function addUser_(user, pw, modules, active) {
  user = String(user || "").trim();
  if (!/^[A-Za-z0-9._@-]{3,40}$/.test(user))
    throw new Error(
      "Username must be 3-40 characters: letters, digits and . _ @ -",
    );
  const ss = SpreadsheetApp.getActive(),
    sh = ss.getSheetByName(WEB.users) || ss.insertSheet(WEB.users);
  if (!sh.getLastRow())
    sh.getRange(1, 1, 1, 6).setValues([
      ["Username", "Salt", "Hash", "Modules", "Active", "Photo"],
    ]);
  const rows = sh.getDataRange().getValues(),
    i = rows.findIndex(
      (r, n) => n > 0 && String(r[0]).toLowerCase() === user.toLowerCase(),
    );
  if (i < 0 && !pw) throw new Error("Password is required for a new user.");
  if (pw) checkPw_(pw, user);
  modules = validTokens_(modules);
  if (!modules) throw new Error("Select at least one access item.");
  active = /^no$/i.test(String(active || "")) ? "No" : "Yes";
  const isAdmin = (r) =>
    String(r[3])
      .split(",")
      .map((x) => x.trim())
      .indexOf("Admin") >= 0 && String(r[4]).toLowerCase() !== "no";
  if (
    i >= 0 &&
    isAdmin(rows[i]) &&
    !(modules.split(",").indexOf("Admin") >= 0 && active === "Yes") &&
    !rows.some((r, n) => n > 0 && n !== i && isAdmin(r))
  )
    throw new Error("At least one active Admin must remain.");
  let salt = i >= 0 ? rows[i][1] : Utilities.getUuid(),
    h = i >= 0 ? rows[i][2] : "";
  if (pw) {
    salt = Utilities.getUuid();
    h = hash2_(salt, pw);
  }
  sh.getRange(i >= 0 ? i + 1 : sh.getLastRow() + 1, 1, 1, 5).setValues([
    [user, salt, h, modules, active],
  ]);
  CacheService.getScriptCache().remove("p_" + user.toLowerCase()); // permissions change for logged-in users immediately
}

function api_login(u, p, mv) {
  u = String(u || "")
    .trim()
    .toLowerCase();
  const c = CacheService.getScriptCache(),
    fk = "f_" + u;
  if ((+c.get(fk) || 0) >= 5)
    throw new Error("Too many attempts. Try again in 10 minutes.");
  const sh = SpreadsheetApp.getActive().getSheetByName(WEB.users);
  if (!sh) throw new Error("The system has not been set up yet.");
  const all = sh.getDataRange().getValues(),
    idx = all.findIndex(
      (x, n) =>
        n > 0 &&
        String(x[0]).toLowerCase() === u &&
        String(x[4]).toLowerCase() !== "no",
    ),
    r = idx > 0 ? all[idx] : null;
  if (!r) hash2_("none", String(p || "").slice(0, 200)); // same work for unknown users, so timing does not reveal who exists
  if (!r || !pwOk_(r[2], r[1], p)) {
    c.put(fk, String((+c.get(fk) || 0) + 1), 600);
    throw new Error("Wrong username or password.");
  }
  c.remove(fk);
  if (String(r[2]).indexOf("v2$") !== 0) {
    const salt = Utilities.getUuid();
    sh.getRange(idx + 1, 2, 1, 2).setValues([[salt, hash2_(salt, p)]]);
  } // upgrade an old-style hash
  const m = String(r[3])
    .split(",")
    .map((x) => x.trim())
    .filter(Boolean);
  const t = Utilities.getUuid();
  c.put("s_" + t, JSON.stringify({ u: r[0], m: m }), WEB.ttl);
  sesKeep_(t, r[0]);
  return { t: t, u: r[0], m: m, boot: boot_({ u: r[0], m: m }, mv) };
}
function api_logout(t) {
  const c = CacheService.getScriptCache(),
    s = c.get("s_" + t);
  if (s) {
    try {
      c.put(
        "on_" + String(JSON.parse(s).u).toLowerCase(),
        JSON.stringify({ t: Date.now(), s: "o" }),
        21600,
      );
    } catch (e) {
      /* ignore */
    }
  }
  c.remove("s_" + t);
  sesDrop_(t);
}
/* ---------- Sessions never expire ----------
 * The fast copy lives in the cache (6 h, the cache's limit); the lasting copy in Script properties. When the cache copy is gone,
 * the session is read back from the properties, so a person stays signed in until they press Sign out (or the admin disables them).
 * Each user keeps at most 10 devices / browsers; signing in on an 11th drops the oldest. */
const SES_MAX = 10;
function sesKeep_(t, u) {
  try {
    const P = PropertiesService.getScriptProperties(),
      uk = "SU_" + String(u).toLowerCase();
    let list = [];
    try {
      list = JSON.parse(P.getProperty(uk) || "[]");
    } catch (e) {
      list = [];
    }
    list.push(t);
    const old =
      list.length > SES_MAX ? list.splice(0, list.length - SES_MAX) : [];
    old.forEach((x) => {
      P.deleteProperty("S_" + x);
      try {
        CacheService.getScriptCache().remove("s_" + x);
      } catch (e) {
        /* ignore */
      }
    });
    P.setProperties({
      ["S_" + t]: JSON.stringify({ u: u, at: Date.now() }),
      [uk]: JSON.stringify(list),
    });
  } catch (e) {
    /* the cache session still works for 6 h */
  }
}
function sesDrop_(t) {
  try {
    const P = PropertiesService.getScriptProperties(),
      v = P.getProperty("S_" + t);
    if (!v) return;
    const u = JSON.parse(v).u,
      uk = "SU_" + String(u).toLowerCase();
    P.deleteProperty("S_" + t);
    const list = JSON.parse(P.getProperty(uk) || "[]").filter((x) => x !== t);
    P.setProperty(uk, JSON.stringify(list));
  } catch (e) {
    /* ignore */
  }
}
/** Cache miss: bring the session back from the lasting copy. */
function sesLoad_(t) {
  if (!t || !/^[\w-]{8,64}$/.test(String(t))) return null;
  try {
    const v = PropertiesService.getScriptProperties().getProperty("S_" + t);
    if (!v) return null;
    const o = JSON.parse(v),
      s = JSON.stringify({ u: o.u, m: [] });
    CacheService.getScriptCache().put("s_" + t, s, WEB.ttl);
    return s;
  } catch (e) {
    return null;
  }
}

/** Live permissions: read from the Users sheet (cached 60 s, cleared the moment an admin saves a user), so a changed tick
 *  applies to people who are already logged in - no re-login needed. */
function perm_(u) {
  const c = CacheService.getScriptCache(),
    k = "p_" + String(u).toLowerCase(),
    hit = c.get(k);
  if (hit) return JSON.parse(hit);
  const r = usersSheet_()
    .getDataRange()
    .getValues()
    .slice(1)
    .find((x) => String(x[0]).toLowerCase() === String(u).toLowerCase());
  const o = r
    ? {
        m: String(r[3])
          .split(",")
          .map((x) => x.trim())
          .filter(Boolean),
        on: String(r[4]).toLowerCase() !== "no",
      }
    : { m: [], on: false };
  c.put(k, JSON.stringify(o), 600); // addUser_ clears it, so access changes still apply at once
  return o;
}
var RL_DONE_ = false;
const RATE_MAX = 120; // calls per user per minute (normal use is under 10)
function ses_(t) {
  const c = CacheService.getScriptCache(),
    s = c.get("s_" + t) || sesLoad_(t);
  if (!s) throw new Error("SESSION");
  const o = JSON.parse(s),
    p = perm_(o.u);
  if (!p.on) throw new Error("SESSION"); // user was disabled or deleted
  if (!RL_DONE_) {
    // one runaway browser tab must not use up everyone's share
    RL_DONE_ = true;
    const k =
        "rl_" +
        String(o.u).toLowerCase() +
        "_" +
        Math.floor(Date.now() / 60000),
      n = (+c.get(k) || 0) + 1;
    try {
      c.put(k, String(n), 120);
    } catch (e) {
      /* ignore */
    }
    if (n > RATE_MAX)
      throw new Error(
        "BUSY: Too many requests from your account in the last minute - please wait a moment.",
      );
  }
  o.m = p.m;
  return o;
}
/* Tokens in Users.Modules: Admin | <Module> (whole module) | <Module>.<screen> (one sub-module). */
function can_(s, key) {
  const d = SH[key];
  return (
    s.m.indexOf("Admin") >= 0 ||
    s.m.indexOf(d.g) >= 0 ||
    s.m.indexOf(d.g + "." + key) >= 0 ||
    s.m.indexOf(d.g + "." + key + ".action") >= 0 ||
    (key === "crm" && s.m.indexOf("Sales.projects") >= 0)
  ); // the CRM replaced Projects: whoever had Projects keeps working in the CRM   // strictly what the admin ticked - no automatic cross-module access
}
/** Action buttons (e.g. Issue on Production lines) need their own explicit tick: <Module>.<screen>.action. A whole-module tick does NOT include it. */
/** Delete needs its own tick too: <Module>.<screen>.delete. "Delete all" is Admin only. Report screens (Stock, Open POs, Purchase Orders) are calculated by the app and cannot be deleted from. */
const DELETABLE = [
  "materials",
  "opening",
  "receipts",
  "issues",
  "allocations",
  "adjustments",
  "requirements",
  "pos",
  "vendors",
  "prod",
  "projects",
  "wos",
  "pis",
  "accounts",
  "payments",
  "mreqs",
  "sites",
  "snags",
  "svisits",
  "sexp",
  "bills",
];
/* Receipts - when is the JC PO# needed? (Admin sets it on the Receipts screen, Script property RCV_PO)
 *   ordered : only when the material was ordered on a PO - then it must be received on that same JC PO#  (default)
 *   always  : every receipt needs a JC PO#
 *   off     : never checked */
const RCV_RULES = {
  ordered:
    "Only when the material was ordered on a PO (must be the same JC PO#)",
  always: "Always required",
  off: "Not required",
};
var RCV_MEMO_ = "";
function rcvRule_() {
  if (RCV_MEMO_) return RCV_MEMO_;
  let r = "";
  try {
    r = PropertiesService.getScriptProperties().getProperty("RCV_PO") || "";
  } catch (e) {}
  return (RCV_MEMO_ = RCV_RULES[r] ? r : "ordered");
}
/** Admin switch: picking a JC PO# in Receive many also fills that PO's materials (and Recd Qty = balance). Off by default. */
function rcvAuto_() {
  try {
    return (
      PropertiesService.getScriptProperties().getProperty("RCV_AUTOFILL") ===
      "1"
    );
  } catch (e) {
    return false;
  }
}
function api_rcvRule(t, rule, autofill) {
  const s = ses_(t);
  if (rule != null || autofill != null) {
    if (s.m.indexOf("Admin") < 0)
      throw new Error("Only an Admin can change this.");
    if (rule != null) {
      if (!RCV_RULES[rule]) throw new Error("Unknown rule.");
      PropertiesService.getScriptProperties().setProperty("RCV_PO", rule);
      RCV_MEMO_ = rule;
    }
    if (autofill != null)
      PropertiesService.getScriptProperties().setProperty(
        "RCV_AUTOFILL",
        autofill ? "1" : "0",
      );
  } else access_(t, "receipts");
  return { rule: rcvRule_(), rules: RCV_RULES, autofill: rcvAuto_() };
}
/** Vendor on a receipt: always the PO's vendor; without a PO only an Admin may type one (inventory sees it read-only). */
function rcvVendorFor_(s, jc, typed, keep, id) {
  const pv = rcvVendor_(jc, id);
  if (pv) return pv;
  /* JC PO# on several vendors and this material is not on it: keep the vendor from the form if it is one of that PO's vendors - never swap in another one */
  const vs = rcvVendors_(jc),
    t0 = String(typed || "").trim(),
    k0 = String(keep || "").trim(),
    on = (v) => vs.some((x) => lc_(x) === lc_(v));
  if (vs.length > 1) {
    if (t0 && on(t0)) return t0;
    if (k0 && on(k0)) return k0;
    throw new Error(
      "JC PO# " +
        String(jc).trim() +
        " is on more than one vendor (" +
        vs.join(", ") +
        ") - choose the vendor this material came from.",
    );
  }
  return s.m.indexOf("Admin") >= 0 ? t0 : k0;
}
/** Each line {id, jc}: refuses a receipt that does not match the PO the material was ordered on. */
function rcvPoCheck_(lines) {
  const rule = rcvRule_();
  if (rule === "off") return;
  const tag = (l, i) => (lines.length > 1 ? "Line " + (i + 1) + ": " : "");
  if (rule === "always") {
    lines.forEach((l, i) => {
      if (!String(l.jc || "").trim())
        throw new Error(tag(l, i) + "JC PO# is required.");
    });
    return;
  }
  const P = list_("pos"),
    pi = (n) => P.h.indexOf(n) + 1,
    by = {};
  P.d.forEach((r) => {
    const id = mk_(r[pi("Material ID")]),
      jc = String(r[pi("JC PO#")] || "").trim();
    if (!id || !jc) return;
    const bal = pi("Balance")
      ? nv_(r[pi("Balance")])
      : nv_(r[pi("Ordered Qty")]) - nv_(r[pi("Received to date")]);
    (by[id] = by[id] || []).push({ jc: jc, open: bal > 0 });
  });
  lines.forEach((l, i) => {
    const pos = by[mk_(l.id)];
    if (!pos) return; // never ordered on a PO - JC PO# is optional
    const jc = String(l.jc || "").trim(),
      open = pos.filter((x) => x.open).map((x) => x.jc),
      all = pos.map((x) => x.jc),
      list = (a) =>
        a
          .filter((x, k) => a.indexOf(x) === k)
          .slice(0, 4)
          .join(", ");
    if (!jc) {
      if (open.length)
        throw new Error(
          tag(l, i) +
            l.id +
            " was ordered on JC PO# " +
            list(open) +
            " - receive it on that PO number.",
        );
      return;
    }
    if (!all.some((x) => lc_(x) === lc_(jc)))
      throw new Error(
        tag(l, i) +
          l.id +
          " is not on JC PO# " +
          jc +
          ". It was ordered on " +
          list(open.length ? open : all) +
          ".",
      );
  });
}
/* Edit for entry screens: same fields as + New; needs the tick <Module>.<screen>.edit (Admin gives it in Users). */
const EDITX = [
  "receipts",
  "issues",
  "allocations",
  "adjustments",
  "requirements",
  "vendors",
];
EDITX.forEach((k) => {
  if (!SH[k].edit)
    Object.defineProperty(SH[k], "edit", {
      get() {
        return SH[k].add;
      },
      enumerable: true,
      configurable: true,
    });
});
/* ---------- Create / Edit on every screen ----------
 * Tokens: <Module>.<screen>.new = Create (+ New / Add), <Module>.<screen>.edit = Edit saved rows.
 * Users saved with the access table carry the token P2: for them Create and Edit need their own tick on every screen.
 * Older users (no P2) keep exactly what they had, so nothing changes until the Admin saves their access again. */
const FORM_NEW = [
  "crm",
  "pis",
  "wos",
  "accounts",
  "payments",
  "sites",
  "snags",
  "svisits",
  "sexp",
  "bills",
  "mreqs",
];
const FORM_EDIT = [
  "crm",
  "pis",
  "wos",
  "accounts",
  "payments",
  "bills",
  "ctrack",
  "prod",
];
const hasX_ = (k, x) => !!(SH[k].x && SH[k].x.indexOf(x) >= 0);
function newable_(k) {
  return !!(SH[k].add || FORM_NEW.indexOf(k) >= 0 || hasX_(k, "new"));
}
function editable_(k) {
  return !!(SH[k].edit || FORM_EDIT.indexOf(k) >= 0 || hasX_(k, "edit"));
}
const pv2_ = (s) => s.m.indexOf("P2") >= 0;
function canNew_(s, key) {
  if (s.m.indexOf("Admin") >= 0) return true;
  return hasX_(key, "new") || pv2_(s)
    ? s.m.indexOf(SH[key].g + "." + key + ".new") >= 0
    : true;
}
function canEdit_(s, key) {
  if (s.m.indexOf("Admin") >= 0) return true;
  return EDITX.indexOf(key) >= 0 || hasX_(key, "edit") || pv2_(s)
    ? s.m.indexOf(SH[key].g + "." + key + ".edit") >= 0
    : true;
}
/** One check for the save of a form: isEdit = changing a saved record, otherwise creating a new one. */
function needNE_(t, key, isEdit) {
  const s = ses_(t),
    d = SH[key];
  if (isEdit ? !canEdit_(s, key) : !canNew_(s, key))
    throw new Error(
      "You can open " +
        d.t +
        " but not " +
        (isEdit ? "edit saved ones" : "create new ones") +
        '. Ask the Admin to tick "' +
        (isEdit ? "Edit" : "Create") +
        '" for ' +
        d.t +
        " in Users.",
    );
}
/** Stock-safe edit of an entry row: the change must not take Available stock below 0; issues keep a valid WO#; receipts follow the JC PO# rule. */
function editGuard_(key, sh, row, v, ss) {
  if (key === "pos" && ("JC PO#" in v || "Vendor" in v)) {
    const h0 = hdrs_(sh),
      c0 = sh.getRange(row, 1, 1, h0.length).getValues()[0],
      g0 = (n) => c0[h0.indexOf(n)];
    const jc = String("JC PO#" in v ? v["JC PO#"] : g0("JC PO#") || "").trim(),
      ven = String("Vendor" in v ? v["Vendor"] : g0("Vendor") || "").trim();
    if (jc && ven) {
      let other = "";
      po_().forEach((x, r) => {
        if (
          r !== row &&
          x.jc &&
          jcKey_(x.jc) === jcKey_(jc) &&
          x.vendor &&
          lc_(x.vendor) !== lc_(ven) &&
          x.act !== "cancelled"
        )
          other = other || x.vendor;
      });
      if (other)
        throw new Error(
          "JC PO# " +
            jc +
            " is already used for " +
            other +
            ". One JC PO# is for one vendor - use a new JC PO# for " +
            ven +
            ".",
        );
    }
    return;
  }
  if (
    [
      "receipts",
      "issues",
      "adjustments",
      "allocations",
      "requirements",
    ].indexOf(key) < 0
  )
    return;
  const h = hdrs_(sh),
    cur = sh.getRange(row, 1, 1, h.length).getValues()[0],
    g = (n) => cur[h.indexOf(n)];
  const qk = {
    receipts: "Recd Qty",
    issues: "Issue Qty",
    adjustments: "Signed Qty (+ / -)",
    allocations: "Allocated Qty",
    requirements: "Required Qty",
  }[key];
  const oM = String(g("Material ID") || "").trim(),
    nM = String(v["Material ID"] != null ? v["Material ID"] : oM).trim();
  const oQ = Number(g(qk)) || 0,
    nQ = v[qk] != null && v[qk] !== "" ? Number(v[qk]) : oQ;
  if (nM && !hasMat_(nM))
    throw new Error("Material ID is not in the Materials master.");
  if (key === "requirements") {
    const P = SpreadsheetApp.getActive().getSheetByName(SH.pos.s),
      ph = hdrs_(P),
      jc = ph.indexOf("JC PO#");
    if (
      jc >= 0 &&
      String(P.getRange(row, jc + 1).getValue()).trim() &&
      (nM !== oM || nQ !== oQ)
    )
      throw new Error(
        "Purchase already ordered this requirement (JC PO# " +
          P.getRange(row, jc + 1).getValue() +
          ") - change it on Purchase Orders instead.",
      );
    return;
  }
  if (key === "issues") issueWoCheck_(v["WO#"] != null ? v["WO#"] : g("WO#"));
  if (key === "receipts") {
    const jc = v["JC PO#"] != null ? v["JC PO#"] : g("JC PO#");
    rcvPoCheck_([{ id: nM, jc: jc }]);
    v["Vendor"] = rcvVendorFor_(
      ss || { m: [] },
      jc,
      v["Vendor"],
      g("Vendor"),
      nM,
    );
    rcvVendorCol_();
  }
  // effect on Available stock: + for receipts / positive adjustments, - for issues / open allocations
  const sign = key === "issues" || key === "allocations" ? -1 : 1,
    openA = (st) => !st || /^open$/i.test(String(st));
  const oEff =
      key === "allocations" && !openA(g("Allocation status")) ? 0 : sign * oQ,
    nEff =
      key === "allocations" &&
      !openA(
        v["Allocation status"] != null
          ? v["Allocation status"]
          : g("Allocation status"),
      )
        ? 0
        : sign * nQ;
  const chk = (m, delta) => {
    if (!m || delta >= 0) return;
    const a = getAvailableQty_(m);
    if (a !== null && a + delta < -1e-9)
      throw new Error(
        "Not enough stock for " +
          m +
          ": this change needs " +
          -delta +
          " but only " +
          a +
          " is available.",
      );
  };
  if (nM === oM) chk(nM, nEff - oEff);
  else {
    chk(oM, -oEff);
    chk(nM, nEff);
  }
}
function canDel_(s, key) {
  return (
    DELETABLE.indexOf(key) >= 0 &&
    (s.m.indexOf("Admin") >= 0 ||
      s.m.indexOf(SH[key].g + "." + key + ".delete") >= 0)
  );
}
/** Extra BOM ticks, each given only by the admin: <Module>.<screen>.new (New WO), .edit (Edit WO), .avail (see the Available Qty column). */
function canX_(s, key, x) {
  return (
    s.m.indexOf("Admin") >= 0 ||
    s.m.indexOf(SH[key].g + "." + key + "." + x) >= 0
  );
}
function needX_(t, key, x, what) {
  if (!canX_(ses_(t), key, x))
    throw new Error(
      "You do not have permission to " +
        what +
        ". Ask the admin to tick it in Users.",
    );
}
/** BOM column visibility. Everyone with BOM access sees PROD_BASE. Available Qty has its own tick (.avail).
 *  Every other column needs Production.prod.col:<Header> (ticked by the admin). WO Status / Created by drive the
 *  draft/publish workflow, so they are always sent but kept off the table unless ticked. */
const PROD_BASE = [
  "Date",
  "WO#",
  "Project No",
  "WO Dt",
  "PDD Shutter",
  "Material ID",
  "Product",
  "Category",
  "Order Qty",
];
const PROD_WF = ["WO Status", "Created by"];
function prodColOk_(s, h) {
  if (s.m.indexOf("Admin") >= 0 || PROD_BASE.indexOf(h) >= 0) return true;
  if (h === "Available Qty") return canX_(s, "prod", "avail");
  return s.m.indexOf("Production.prod.col:" + h) >= 0;
}
function prodView_(s, tbl) {
  const keep = [],
    hide = [];
  tbl.h.forEach((h, i) => {
    if (prodColOk_(s, h)) keep.push(i);
    else if (PROD_WF.indexOf(h) >= 0) {
      keep.push(i);
      hide.push(h);
    }
  });
  return {
    h: keep.map((i) => tbl.h[i]),
    d: tbl.d.map((r) => [r[0]].concat(keep.map((i) => r[i + 1]))),
    hide: hide,
  };
}
/** Extra BOM columns the admin can grant (header row only - cheap). */
function prodExtraCols_() {
  try {
    const sh = SpreadsheetApp.getActive().getSheetByName(
      INV_CFG.productionSheet,
    );
    return sh
      .getRange(INV_CFG.headerRow, 1, 1, sh.getLastColumn())
      .getDisplayValues()[0]
      .map((x) => String(x).trim())
      .filter(
        (h) =>
          h &&
          h !== "(extra field)" &&
          PROD_BASE.indexOf(h) < 0 &&
          h !== "Available Qty",
      );
  } catch (e) {
    return [];
  }
}
function canAct_(s, key) {
  const d = SH[key];
  return (
    s.m.indexOf("Admin") >= 0 || s.m.indexOf(d.g + "." + key + ".action") >= 0
  );
}
function access_(t, key) {
  const s = ses_(t),
    d = SH[key];
  if (!d) throw new Error("Unknown screen.");
  if (!can_(s, key)) throw new Error("You do not have access to " + d.t + ".");
  return d;
}
function admin_(t) {
  const s = ses_(t);
  if (s.m.indexOf("Admin") < 0) throw new Error("Admin only.");
  return s;
}

function usersSheet_() {
  return SpreadsheetApp.getActive().getSheetByName(WEB.users);
}
function userRow_(sh, u) {
  const v = sh.getDataRange().getValues(),
    i = v.findIndex(
      (r, n) => n > 0 && String(r[0]).toLowerCase() === String(u).toLowerCase(),
    );
  return i < 0 ? null : { i: i + 1, r: v[i] };
}
function api_users(t) {
  admin_(t);
  const d = usersSheet_().getDataRange().getValues().slice(1);
  const rows = d
    .map((r, i) => [i + 2, r[0], r[3], r[4], r[5] || ""])
    .filter((r) => r[1] && r[1] !== "undefined");
  const got = CacheService.getScriptCache().getAll(
      rows.map((r) => "on_" + String(r[1]).toLowerCase()),
    ),
    on = {};
  rows.forEach((r) => {
    const v = got["on_" + String(r[1]).toLowerCase()];
    if (v)
      try {
        on[r[1]] = JSON.parse(v);
      } catch (e) {
        /* ignore */
      }
  });
  return {
    h: ["Username", "Modules", "Active", "Photo"],
    d: rows,
    on: on,
    now: Date.now(),
  };
}
function api_addUser_x_(t, o) {
  admin_(t);
  addUser_(o["Username"], o["Password"], o["Modules"], o["Active"]);
  return "ok";
}
function api_changePw(t, o) {
  const s = ses_(t),
    sh = usersSheet_(),
    u = userRow_(sh, s.u),
    c = CacheService.getScriptCache(),
    fk = "f_" + String(s.u).toLowerCase();
  if ((+c.get(fk) || 0) >= 5)
    throw new Error("Too many attempts. Try again in 10 minutes.");
  if (!u || !pwOk_(u.r[2], u.r[1], o && o.old)) {
    c.put(fk, String((+c.get(fk) || 0) + 1), 600);
    throw new Error("Current password is wrong.");
  }
  c.remove(fk);
  checkPw_(o.pw, s.u);
  const salt = Utilities.getUuid();
  sh.getRange(u.i, 2, 1, 2).setValues([[salt, hash2_(salt, String(o.pw))]]);
  return "ok";
}
function api_photo(t, data) {
  const s = ses_(t);
  if (
    typeof data !== "string" ||
    data.length > 45000 ||
    !/^data:image\/(jpeg|png|webp);base64,[A-Za-z0-9+\/]+={0,2}$/.test(data)
  )
    throw new Error("Photo is too large or not a valid image.");
  const sh = usersSheet_(),
    u = userRow_(sh, s.u);
  sh.getRange(1, 6).setValue("Photo");
  sh.getRange(u.i, 6).setValue(data);
  return "ok";
}

/* ---------- helpers ---------- */
/** Saves take turns on one lock. The work done while holding it is kept as small as possible (validation and slow
 *  housekeeping run outside), so 8+ people saving together each wait well under a second or two. If it is still busy
 *  after 25 s the browser gets BUSY and retries by itself. */
/** Every save runs inside this one lock. If the browser re-sends a save it already made (it retries when Google's
 *  reply is lost), the request id is recognised and the first result is returned instead of saving twice. */
var REQ_ID_ = "",
  REQ_N_ = 0;
function locked_(fn) {
  const l = LockService.getScriptLock();
  const w0 = Date.now(),
    got = l.tryLock(25000);
  PERF_LOCK_ += Date.now() - w0;
  if (!got) throw new Error("BUSY: Many people are saving right now.");
  MEMO_ = {}; // anything worked out before the lock may be out of date
  const dk = REQ_ID_ ? "lk_" + REQ_ID_ + "_" + REQ_N_++ : "",
    c = CacheService.getScriptCache();
  try {
    if (dk) {
      const hit = c.get(dk);
      if (hit)
        return JSON.parse(hit, (k, x) =>
          x && typeof x === "object" && x.__d != null ? new Date(x.__d) : x,
        );
    }
    const out = fn();
    if (dk) {
      try {
        const j = JSON.stringify(
          out === undefined ? null : out,
          function (k, x) {
            const o = this[k];
            return o instanceof Date ? { __d: o.getTime() } : x;
          },
        );
        if (j.length < 90000) c.put(dk, j, 600);
      } catch (e) {
        /* not storable: no retry protection for this one */
      }
    }
    return out;
  } finally {
    l.releaseLock();
  }
}
/** Plain text for a sheet cell: no control characters, bounded length, and never interpreted as a formula. */
function txt_(v, max) {
  max = max || 300;
  let s = String(v == null ? "" : v)
    .replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F\u007F]/g, "")
    .trim();
  if (s.length > max) s = s.slice(0, max);
  return /^[=+\-@\t\r]/.test(s) && !/^[+-]?\d+(\.\d+)?$/.test(s) ? "'" + s : s;
}
function num_(v, what) {
  const x = Number(v);
  if (!isFinite(x) || Math.abs(x) > 1e9)
    throw new Error((what || "Value") + " is not a valid number.");
  return x;
}
function date_(v) {
  v = String(v || "").trim();
  if (!v) return null;
  const mm = v.match(/^(\d{1,2})[- ]([A-Za-z]{3})[A-Za-z]*[- ](\d{2}|\d{4})$/); // also accept 04-Nov-2026
  if (mm) {
    const mo =
      [
        "jan",
        "feb",
        "mar",
        "apr",
        "may",
        "jun",
        "jul",
        "aug",
        "sep",
        "oct",
        "nov",
        "dec",
      ].indexOf(mm[2].toLowerCase()) + 1;
    if (mo)
      v =
        (mm[3].length === 2 ? "20" + mm[3] : mm[3]) +
        "-" +
        String(mo).padStart(2, "0") +
        "-" +
        mm[1].padStart(2, "0");
  }
  if (!/^\d{4}-\d{2}-\d{2}$/.test(v)) throw new Error("Invalid date: " + v);
  const d = sheetDate_(v); // midnight in the sheet's time zone = the exact day picked
  if (!d || isNaN(d.getTime())) throw new Error("Invalid date: " + v);
  return d;
}
function today_() {
  return bizDay_(0);
} // India calendar day
/* Cache: gzip + base64 in 90 KB chunks, read with one getAll. Writes clear only the tables they affect.
 * Two layers: r_<sheet> = the typed data of one sheet, t_<screen> = a finished screen (built from r_ caches in memory).
 * VIEW_RAW says which sheets each screen is calculated from, so a save clears exactly the screens it changes. */
const STOCK_RAW = [
  "materials",
  "opening",
  "receipts",
  "issues",
  "adjustments",
  "allocations",
  "requirements",
  "pos",
];
const VIEW_RAW = {
  materials: ["materials"],
  vendors: ["vendors"],
  projects: ["projects"],
  crm: ["projects", "crm", "pis"],
  pis: ["pis"],
  accounts: ["accounts", "payments"],
  payments: ["payments", "accounts"],
  mreqs: ["mreqs", "materials", "pos", "requirements", "receipts", "opening"],
  ctrack: ["ctrack", "accounts", "payments", "wos"],
  opening: ["opening", "materials"],
  allocations: ["allocations", "materials"],
  adjustments: ["adjustments", "materials"],
  receipts: ["receipts", "materials", "pos", "requirements", "allocations"],
  issues: STOCK_RAW,
  requirements: STOCK_RAW,
  pos: STOCK_RAW,
  openpos: STOCK_RAW,
  stock: STOCK_RAW,
  prod: STOCK_RAW.concat(["prod"]),
  wos: [
    "wos",
    "prod",
    "materials",
    "pos",
    "requirements",
    "receipts",
    "opening",
  ],
  rates: ["materials", "pos", "requirements", "receipts", "opening"],
  inward: ["receipts", "materials", "pos", "requirements"],
  sites: ["sites", "snags", "svisits", "sexp"],
  snags: ["sites", "snags", "svisits", "sexp"],
  svisits: ["sites", "snags", "svisits", "sexp"],
  sexp: ["sites", "snags", "svisits", "sexp"],
  bills: ["bills"],
};
const RAW_TTL = 21600,
  VIEW_TTL = 21600; // 6 h; every save clears what it changes, and finished screens are rebuilt when the day changes
/** Header row of a sheet, read once per request (trailing empty columns dropped). */
var HDR_ = {};
function hdrs_(sh) {
  const k = sh.getName();
  if (HDR_[k]) return HDR_[k];
  const lc = sh.getLastColumn(),
    h = lc
      ? sh
          .getRange(INV_CFG.headerRow, 1, 1, lc)
          .getDisplayValues()[0]
          .map((x) => String(x).trim())
      : [];
  while (h.length && !h[h.length - 1]) h.pop();
  return (HDR_[k] = h);
}
/** keys = the sheet(s) just written. Writes are flushed first, then a new generation stamp is set, then caches go,
 *  so a slow reader that started before this save can never put old data back into the cache (see gen_). */
function bust_(keys) {
  keys = [].concat(keys);
  const mem = MEMO_;
  MEMO_ = {};
  try {
    SpreadsheetApp.flush();
  } catch (e) {
    /* ignore */
  }
  const c = CacheService.getScriptCache(),
    now = String(Date.now()),
    st = {};
  const views = Object.keys(VIEW_RAW).filter((v) =>
    VIEW_RAW[v].some((r) => keys.indexOf(r) >= 0),
  );
  keys.forEach(
    (k) => (st["g_" + k] = now + "." + Math.floor(Math.random() * 1e6)),
  );
  views.concat(["dash"]).forEach((k) => (st["v_" + k] = now));
  if (keys.indexOf("accounts") >= 0 || keys.indexOf("payments") >= 0)
    st["v_bell"] = now; // due now may have changed - the bells refresh          // "this screen changed at ..." - open browsers refresh it
  try {
    c.putAll(st, 21600);
  } catch (e) {
    /* ignore */
  }
  /* write-through: a sheet where this request only added / edited known rows keeps its cached copy - only those rows are
     re-read and swapped in (a 3,000-row sheet is not read again after every save). Anything else is thrown away as before. */
  const kept = keys.filter(
    (k) => TOUCH_[k] && rawPatch_(k, Object.keys(TOUCH_[k]).map(Number), mem),
  );
  keys.forEach((k) => delete TOUCH_[k]);
  c.removeAll(
    keys
      .filter((k) => kept.indexOf(k) < 0)
      .map((k) => "r_" + k + "_n")
      .concat(views.map((v) => ckey_("t_" + v) + "_n")),
  );
}
/* ---------- write-through cache ----------
 * touch_(key, rows): this request wrote these sheet rows (a new row or an edit, never a delete / insert that moves rows).
 * bust_ then re-reads ONLY those rows and patches the cached copy of the sheet. ROWS_ keeps them for the reply, so the
 * browser gets just the changed rows back instead of downloading the whole screen again. */
var TOUCH_ = {},
  ROWS_ = {};
function touch_(key, rows) {
  const t = (TOUCH_[key] = TOUCH_[key] || {}),
    r = (ROWS_[key] = ROWS_[key] || {});
  [].concat(rows).forEach((x) => {
    x = Number(x);
    if (x > 0) {
      t[x] = 1;
      r[x] = 1;
    }
  });
}
const NO_PATCH = { pos: 1, prod: 1 }; // Purchase Orders has no key column; BOM keeps its own caches
function rawPatch_(key, rows, mem) {
  try {
    if (NO_PATCH[key] || !SH[key] || !rows.length || rows.length > 400)
      return false;
    const base = (mem && mem["r:" + key]) || cget_("r_" + key);
    if (!base || !base.d || !(Date.now() - (base._at || 0) < 1200000))
      return false; // a full re-read at least every 20 min keeps it honest
    const sh =
      key === "projects"
        ? projSheet_()
        : SpreadsheetApp.getActive().getSheetByName(SH[key].s);
    if (!sh) return false;
    const h = hdrs_(sh);
    if (JSON.stringify(h) !== JSON.stringify(base.h)) return false; // a column was added: read it all
    const k = h.map((x) => x.toLowerCase()).indexOf(SH[key].k.toLowerCase());
    if (k < 0) return false;
    const fresh = {};
    rows.sort((a, b) => a - b);
    for (let i = 0; i < rows.length; ) {
      // one read per run of neighbouring rows
      let j = i;
      while (j + 1 < rows.length && rows[j + 1] === rows[j] + 1) j++;
      const rg = sh.getRange(rows[i], 1, j - i + 1, h.length),
        disp = rg.getDisplayValues(),
        raw = rg.getValues();
      disp.forEach((r, n) => {
        fresh[rows[i] + n] =
          String(r[k]).trim() === ""
            ? null
            : [rows[i] + n].concat(
                r.map((x, q) =>
                  raw[n][q] instanceof Date ? fmtDate_(raw[n][q]) : x,
                ),
              );
      });
      i = j + 1;
    }
    const d = base.d.filter((r) => !(r[0] in fresh));
    Object.keys(fresh).forEach((r) => {
      if (fresh[r]) d.push(fresh[r]);
    });
    d.sort((a, b) => a[0] - b[0]);
    const T = { h: base.h, d: d, _at: base._at };
    cput_("r_" + key, T, RAW_TTL);
    MEMO_["r:" + key] = T;
    return true;
  } catch (e) {
    return false;
  }
}
/** Cheap poll (cache only): when did each screen last change? Lets every open browser show other people's saves. */
/** Every open app checks in every 30 s; that check-in also says "I'm here" (a = active, i = idle / tab in background). */
function api_changes(t, st) {
  const s = ses_(t);
  try {
    CacheService.getScriptCache().put(
      "on_" + String(s.u).toLowerCase(),
      JSON.stringify({ t: Date.now(), s: st === "i" ? "i" : "a" }),
      21600,
    );
  } catch (e) {
    /* ignore */
  }
  const ks = Object.keys(SH).concat(["dash", "bell"]),
    got = CacheService.getScriptCache().getAll(ks.map((k) => "v_" + k)),
    out = {};
  ks.forEach((k) => {
    if (got["v_" + k]) out[k] = Number(got["v_" + k]);
  });
  return out;
}
/** Cache key: finished screens ('t_...', lists, config) belong to one code version, so a new deploy never shows screens
    worked out by the old code. Raw sheet data ('r_') and change stamps ('g_', 'v_') do not depend on the code and are shared. */
function ckey_(k) {
  return /^(r_|g_|v_)/.test(k) ? k : APP_RELEASE.v + ":" + k;
}
function cget_(k) {
  k = ckey_(k);
  const c = CacheService.getScriptCache(),
    n = +c.get(k + "_n");
  if (!n) return null;
  const keys = [];
  for (let i = 0; i < n; i++) keys.push(k + "_" + i);
  const got = c.getAll(keys),
    p = [];
  for (let i = 0; i < n; i++) {
    if (got[keys[i]] == null) return null;
    p.push(got[keys[i]]);
  }
  try {
    return JSON.parse(
      Utilities.ungzip(
        Utilities.newBlob(
          Utilities.base64Decode(p.join("")),
          "application/x-gzip",
        ),
      ).getDataAsString(),
    );
  } catch (e) {
    return null;
  }
}
function cput_(k, o, ttl) {
  k = ckey_(k);
  const s = Utilities.base64Encode(
      Utilities.gzip(
        Utilities.newBlob(JSON.stringify(o), "application/json", "x"),
      ).getBytes(),
    ),
    p = {};
  let n = 0;
  for (let i = 0; i < s.length; i += 90000)
    p[k + "_" + n++] = s.substr(i, 90000);
  p[k + "_n"] = String(n);
  try {
    CacheService.getScriptCache().putAll(p, ttl || 300);
  } catch (e) {
    /* too large: just skip caching */
  }
}

/** Last `limit` rows as display strings: {h, d:[[sheetRow, ...values]]}. cols null = every real header. */
function table_(name, key, cols, limit) {
  const sh = SpreadsheetApp.getActive().getSheetByName(name);
  const lc = sh.getLastColumn(),
    all = sh.getRange(INV_CFG.headerRow, 1, 1, lc).getDisplayValues()[0];
  const lower = all.map((x) => String(x).trim().toLowerCase());
  const k = lower.indexOf(key.toLowerCase());
  const use = cols
    ? cols.map((c) => lower.indexOf(c.toLowerCase()))
    : all
        .map((x, i) => (x && x !== "(extra field)" ? i : -1))
        .filter((i) => i >= 0);
  const h = use.map((i) => (i < 0 ? "" : all[i]));
  const f = INV_CFG.firstDataRow,
    n = Math.max(1, sh.getMaxRows() - f + 1);
  const kv = sh.getRange(f, k + 1, n, 1).getDisplayValues();
  let last = -1;
  for (let i = kv.length - 1; i >= 0; i--)
    if (kv[i][0].trim() !== "") {
      last = i;
      break;
    }
  if (last < 0) return { h: h, d: [] };
  const start = Math.max(0, last - limit + 1);
  const rg = sh.getRange(f + start, 1, last - start + 1, lc),
    block = rg.getDisplayValues(),
    raw = rg.getValues(),
    d = [];
  block.forEach((r, i) => {
    if (r[k].trim() !== "")
      d.push(
        [f + start + i].concat(
          use.map((j) =>
            j < 0 ? "" : raw[i][j] instanceof Date ? fmtDate_(raw[i][j]) : r[j],
          ),
        ),
      );
  });
  return { h: h, d: d };
}
/* =====================================================================
 * CALCULATION LAYER - the sheets only store what people type. Everything the sheet formulas used to work out
 * (material details, IDs, stock, purchase status, PO balance / alert, Open POs, BOM stock check, Check columns)
 * is calculated here in memory, in one pass, from cached copies of the typed data. No sheet recalculation on saves.
 * The rules below are exactly the old formulas, written in script.
 * ===================================================================== */
var MEMO_ = {};
/** Current generation stamps of some sheets (changes on every save to them). */
function gen_(keys) {
  const g = CacheService.getScriptCache().getAll(keys.map((k) => "g_" + k));
  return keys.map((k) => g["g_" + k] || "0").join("|");
}
/** Typed data of one sheet: {h: headers, d: [[sheetRow, ...cells as text]]}. Rows without the key column are skipped
 *  (Purchase Orders has no key of its own: it is lined up row by row with Requirements, so every used row is kept). */
function rawRead_(key) {
  const sh = SpreadsheetApp.getActive().getSheetByName(SH[key].s),
    f = INV_CFG.firstDataRow;
  if (!sh)
    return {
      h:
        key === "wos"
          ? woHead_()
          : key === "projects"
            ? projHead_()
            : key === "pis"
              ? PI_HEAD
              : key === "accounts"
                ? ACC_HEAD
                : key === "payments"
                  ? PAY_HEAD
                  : key === "mreqs" && typeof MR_HEAD !== "undefined"
                    ? MR_HEAD
                    : key === "ctrack" && typeof CT_HEAD !== "undefined"
                      ? CT_HEAD
                      : typeof SITE_HEADS !== "undefined" && SITE_HEADS[key]
                        ? SITE_HEADS[key]
                        : key === "bills" && typeof BILL_HEAD !== "undefined"
                          ? BILL_HEAD
                          : [],
      d: [],
    }; // a tab not created yet (Work Orders before the first WO)
  const h = hdrs_(sh),
    lc = h.length;
  const k =
    key === "pos"
      ? -1
      : h.map((x) => x.toLowerCase()).indexOf(SH[key].k.toLowerCase());
  let n = sh.getLastRow() - f + 1;
  if (k >= 0 && n > 0) {
    const kv = sh.getRange(f, k + 1, n, 1).getDisplayValues();
    while (n > 0 && String(kv[n - 1][0]).trim() === "") n--;
  }
  const d = [];
  if (n > 0 && lc > 0) {
    const rg = sh.getRange(f, 1, n, lc),
      disp = rg.getDisplayValues(),
      raw = rg.getValues();
    for (let i = 0; i < n; i++) {
      const r = disp[i];
      if (
        k >= 0
          ? String(r[k]).trim() === ""
          : !r.some((x) => String(x).trim() !== "")
      )
        continue;
      d.push(
        [f + i].concat(
          r.map((x, j) =>
            raw[i][j] instanceof Date ? fmtDate_(raw[i][j]) : x,
          ),
        ),
      );
    }
  }
  return { h: h, d: d };
}
function raw_(key) {
  const m = "r:" + key;
  if (MEMO_[m]) return MEMO_[m];
  let o = cget_("r_" + key);
  if (!o) {
    const g0 = gen_([key]);
    o = rawRead_(key);
    o._at = Date.now();
    if (gen_([key]) === g0) cput_("r_" + key, o, RAW_TTL);
  }
  return (MEMO_[m] = o);
}
/** A finished screen {h, d}. fresh = rebuild it now (the typed-data caches are always current, so this is cheap). */
function list_(key, fresh) {
  const m = "v:" + key;
  if (!fresh && MEMO_[m]) return MEMO_[m];
  let o = fresh ? null : cget_("t_" + key);
  const day = todayKey_();
  if (o && o._day !== day) o = null; // "Overdue" / "today" depend on the date
  if (!o) {
    const deps = VIEW_RAW[key],
      g0 = gen_(deps);
    o = VIEW_[key]();
    o._day = day;
    if (gen_(deps) === g0) cput_("t_" + key, o, VIEW_TTL);
  }
  return (MEMO_[m] = o);
}

/* ---- small helpers ---- */
const IDS = {
  payments: ["Payment ID", "PAY-", 5],
  projects: ["Inquiry ID", "INQ-", 5],
  receipts: ["Receipt ID", "RCV-", 5],
  issues: ["Issue ID", "ISS-", 5],
  allocations: ["Alloc ID", "ALC-", 5],
  requirements: ["Req ID", "REQ-", 5],
  vendors: ["Vendor ID", "V-", 3],
  pis: ["PI No", "", 4],
  mreqs: ["MR No", "MR-", 5],
  sites: ["Site ID", "SITE-", 4],
  snags: ["Snag ID", "SNG-", 5],
  svisits: ["Visit ID", "VIS-", 5],
  sexp: ["Expense ID", "EXP-", 5],
  bills: ["Voucher No", "PB-", 5],
}; // PI numbers continue the estimate numbers: the first PI is 2501
/** Fallback only, for an old row that has no stored ID: prefix + (row - 2), like the old sheet formula. */
function idFor_(key, row) {
  const r = IDS[key];
  return r ? r[1] + String(Number(row) - 2).padStart(r[2], "0") : "";
}
/** The next n IDs of a table (caller holds the save lock). A running counter: deleted rows never make an ID come back,
 *  and IDs no longer depend on the row number, so rows can really be deleted. */
function nextIds_(key, n) {
  const r = IDS[key];
  if (!r || !(n > 0)) return [];
  const T = raw_(key),
    g = ix_(T);
  let max = 0;
  T.d.forEach((x) => {
    const v = String(g(x, r[0])).trim().toUpperCase();
    if (v.indexOf(r[1]) === 0) {
      const m = v.match(/(\d+)$/);
      if (m) max = Math.max(max, Number(m[1]));
    }
  });
  const P = PropertiesService.getScriptProperties(),
    pk = "seq_" + key;
  max = Math.max(max, Number(P.getProperty(pk)) || 0);
  if (key === "pis") max = Math.max(max, PI_START);
  const out = [];
  for (let i = 1; i <= n; i++)
    out.push(r[1] + String(max + i).padStart(r[2], "0"));
  P.setProperty(pk, String(max + n));
  return out;
}
function idOpt_(key) {
  const r = IDS[key],
    o = {};
  if (r) o[r[0]] = nextIds_(key, 1)[0];
  return o;
}
/** Purchase Orders row N belongs to Requirements row N. Makes sure the row exists, empties any purchase fields left in it,
 *  and writes Req ID / Req Dt / Material ID there as plain values so the tab is readable on its own. */
function poStamp_(list) {
  if (!list.length) return;
  const sh = SpreadsheetApp.getActive().getSheetByName(SH.pos.s),
    top = Math.max.apply(
      null,
      list.map((x) => x.row),
    );
  if (top > sh.getMaxRows())
    sh.insertRowsAfter(sh.getMaxRows(), top - sh.getMaxRows() + 200);
  clearPo_(list.map((x) => x.row));
  list.forEach((x) =>
    fastWrite_(
      sh,
      x.row,
      {},
      { "Req ID": x.id, "Req Dt": x.dt, "Material ID": x.mat },
    ),
  );
}
function mk_(s) {
  return String(s == null ? "" : s)
    .trim()
    .toUpperCase();
} // Material ID match (sheet lookups ignore case)
function lc_(s) {
  return String(s == null ? "" : s)
    .trim()
    .toLowerCase();
}
function blank_(s) {
  return String(s == null ? "" : s).trim() === "";
}
function nv_(s) {
  const x = Number(
    String(s == null ? "" : s)
      .replace(/,/g, "")
      .trim(),
  );
  return isFinite(x) ? x : 0;
} // like N(): text and blanks count as 0
function isNum_(s) {
  const t = String(s == null ? "" : s)
    .replace(/,/g, "")
    .trim();
  return t !== "" && isFinite(Number(t));
}
function fmtN_(x) {
  return String(Math.round(Number(x) * 1000) / 1000);
}
const MON_ = {
  jan: 1,
  feb: 2,
  mar: 3,
  apr: 4,
  may: 5,
  jun: 6,
  jul: 7,
  aug: 8,
  sep: 9,
  oct: 10,
  nov: 11,
  dec: 12,
};
/** 04-Nov-2026 -> 20261104 (NaN if it is not a date) - for "is this date before today". */
function dk_(s) {
  if (s && typeof s === "object" && typeof s.getTime === "function")
    return Number(Utilities.formatDate(s, sheetTz_(), "yyyyMMdd"));
  const m = String(s || "")
    .trim()
    .match(/^(\d{1,2})[- ]([A-Za-z]{3})[A-Za-z]*[- ](\d{2}|\d{4})$/);
  if (m && MON_[m[2].toLowerCase()])
    return (
      Number(m[3].length === 2 ? "20" + m[3] : m[3]) * 10000 +
      MON_[m[2].toLowerCase()] * 100 +
      Number(m[1])
    );
  const i = String(s || "")
    .trim()
    .match(/^(\d{4})-(\d{2})-(\d{2})$/);
  return i ? Number(i[1] + i[2] + i[3]) : NaN;
}
function todayKey_() {
  return dk_(today_());
}
/** Column getter for a raw table: ix_(T)(row, 'Header') -> cell text ('' if the column does not exist). */
function ix_(T) {
  const m = {};
  T.h.forEach((x, i) => {
    const l = x.toLowerCase();
    if (l && !(l in m)) m[l] = i + 1;
  });
  return (r, n) => {
    const i = m[String(n).toLowerCase()];
    return i && r ? (r[i] == null ? "" : r[i]) : "";
  };
}
/** Material fields shown on the report screens (Config sheet, Field 1..12). */
function cfgFields_() {
  let o = cget_("cfgf");
  if (o) return o;
  try {
    o = SpreadsheetApp.getActive()
      .getSheetByName("Config")
      .getRange("B3:B14")
      .getDisplayValues()
      .map((r) => String(r[0]).trim())
      .filter(Boolean);
  } catch (e) {
    o = null;
  }
  if (!o || !o.length)
    o = mat_().T.h.filter(
      (h) => h && ["Material ID", "Rule", "Active"].indexOf(h) < 0,
    );
  cput_("cfgf", o, 21600);
  return o;
}

/* ---- materials ---- */
function mat_() {
  if (MEMO_.mat) return MEMO_.mat;
  const T = raw_("materials"),
    g = ix_(T),
    map = new Map(),
    cols = {};
  T.h.forEach((h, i) => {
    if (
      h &&
      ["Material ID", "(extra field)", "Rate", "Rule", "Active"].indexOf(h) <
        0 &&
      !(h in cols)
    )
      cols[h] = i + 1;
  });
  T.d.forEach((r) => {
    const k = mk_(g(r, "Material ID"));
    if (k && !map.has(k)) map.set(k, r);
  });
  return (MEMO_.mat = { T: T, map: map, cols: cols });
}
/** One material detail, exactly like the old lookup formula: blank ID -> "", unknown ID -> "Not found". */
function matVal_(id, h) {
  if (blank_(id)) return "";
  const M = mat_(),
    r = M.map.get(mk_(id));
  return r ? String(r[M.cols[h]] == null ? "" : r[M.cols[h]]) : "Not found";
}
function hasMat_(id) {
  return !blank_(id) && mat_().map.has(mk_(id));
}

/** Builds a screen from a raw sheet table: same columns and order as the sheet, calculated cells filled in.
 *  fill(x) gets x.row, x.g(header) and x.s(header, value). Material detail columns are filled from idHeader. */
/** Adds worked-out columns (not stored in the sheet) to a table before shape_. */
/** Put these columns first, in this order (the rest keep their order after them). */
function moveFront_(V, first) {
  const f = first.filter((n) => V.h.indexOf(n) >= 0),
    rest = V.h.filter((n) => f.indexOf(n) < 0),
    h = f.concat(rest),
    ix = h.map((n) => V.h.indexOf(n));
  return { h: h, d: V.d.map((r) => [r[0]].concat(ix.map((i) => r[i + 1]))) };
}
/** Receipts > "Reserved for WO": each reservation (Allocations) of a material belongs to the latest receipt of that material on or
   before its date - so the line shows which WO the material was set aside for after it came in. One pass over each sheet.
   Text per WO: "WO 3216: 5 Pcs (Open, ALC-00003, 20-Nov-2026, by Surendar)" - the screen shows it as chips. */
function rcvReserved_(T, g) {
  const A = raw_("allocations"),
    ag = ix_(A);
  if (!A.d.length) return {};
  const byMat = {};
  T.d.forEach((r) => {
    const m = mk_(g(r, "Material ID")),
      k = dk_(g(r, "Receipt Dt"));
    if (m && k) (byMat[m] = byMat[m] || []).push({ row: r[0], k: k });
  });
  Object.keys(byMat).forEach((m) =>
    byMat[m].sort((a, b) => a.k - b.k || a.row - b.row),
  );
  const M = mat_(),
    uc = M.cols["Unit"],
    out = {};
  A.d.forEach((r) => {
    const m = mk_(ag(r, "Material ID")),
      k = dk_(ag(r, "Alloc Dt")),
      L = byMat[m],
      q = nv_(ag(r, "Allocated Qty"));
    if (!L || !k || !(q > 0)) return;
    let hit = null;
    for (let i = L.length - 1; i >= 0; i--)
      if (L[i].k <= k) {
        hit = L[i];
        break;
      }
    if (!hit) return;
    const mr = M.map.get(m),
      u = mr && uc ? String(mr[uc] || "").trim() : "",
      st = String(ag(r, "Allocation status") || "Open").trim() || "Open",
      wo = String(ag(r, "WO#") || "").trim();
    const bits = [
      st,
      String(ag(r, "Alloc ID") || "").trim(),
      String(ag(r, "Alloc Dt") || "").trim(),
      String(ag(r, "Allocated by") || "").trim()
        ? "by " + String(ag(r, "Allocated by")).trim()
        : "",
    ].filter(Boolean);
    (out[hit.row] = out[hit.row] || []).push(
      (wo ? "WO " + wo : "No WO") +
        ": " +
        fmtN_(r2_(q)) +
        (u ? " " + u : "") +
        " (" +
        bits.join(", ") +
        ")",
    );
  });
  Object.keys(out).forEach((k) => (out[k] = out[k].join("; ")));
  return out;
}
/** Move column `name` of a finished view to sit right after column `after` (the row number stays first). */
function moveCol_(V, name, after) {
  const f = V.h.indexOf(name),
    t = V.h.indexOf(after);
  if (f < 0 || t < 0 || f === t + 1) return V;
  const h = V.h.slice();
  h.splice(f, 1);
  const t2 = h.indexOf(after) + 1;
  h.splice(t2, 0, name);
  return {
    h: h,
    d: V.d.map((r) => {
      const c = r.slice(1),
        v = c.splice(f, 1)[0];
      c.splice(t2, 0, v);
      return [r[0]].concat(c);
    }),
  };
}
function plus_(T, names) {
  const miss = names.filter(
    (n) => !T.h.some((h) => String(h).toLowerCase() === n.toLowerCase()),
  );
  return miss.length
    ? { h: T.h.concat(miss), d: T.d.map((r) => r.concat(miss.map(() => ""))) }
    : T;
}
/** Rate of one receipt: the rate on its own PO line (JC PO# + material), else the latest purchase rate, else the standard rate. */
function rcvRate_(jc, id) {
  if (!MEMO_.porate) {
    const m = {};
    po_().forEach((o) => {
      if (o.jc && nv_(o.rate) > 0)
        m[lc_(o.jc) + "|" + mk_(o.mat)] = nv_(o.rate);
    });
    MEMO_.porate = m;
  }
  const k = lc_(jc) + "|" + mk_(id),
    v = MEMO_.porate[k];
  if (v > 0) return { rate: v, src: "PO " + jc };
  const r = rates_()[mk_(id)];
  return r
    ? {
        rate: r.rate,
        src: r.src === "Standard rate" ? "Standard rate" : "Latest " + r.src,
      }
    : { rate: "", src: "No rate" };
}
function shape_(T, idHeader, fill) {
  const idx = {};
  T.h.forEach((x, i) => {
    const l = x.toLowerCase();
    if (l && !(l in idx)) idx[l] = i + 1;
  });
  const use = T.h
      .map((x, i) => (x && x !== "(extra field)" ? i : -1))
      .filter((i) => i >= 0),
    h = use.map((i) => T.h[i]);
  const mc = idHeader ? h.filter((x) => x in mat_().cols) : [];
  const d = T.d.map((r0) => {
    const r = r0.slice(),
      x = {
        row: r[0],
        g: (n) => {
          const i = idx[n.toLowerCase()];
          return i ? (r[i] == null ? "" : r[i]) : "";
        },
        s: (n, v) => {
          const i = idx[n.toLowerCase()];
          if (i)
            r[i] =
              v == null ? "" : typeof v === "number" ? fmtN_(v) : String(v);
        },
      };
    if (idHeader) {
      const id = x.g(idHeader);
      mc.forEach((c) => x.s(c, matVal_(id, c)));
    }
    if (fill) fill(x);
    return [r[0]].concat(use.map((i) => (r[i + 1] == null ? "" : r[i + 1])));
  });
  return { h: h, d: d };
}
function setId_(key, x) {
  const r = IDS[key];
  if (r && blank_(x.g(r[0]))) x.s(r[0], idFor_(key, x.row));
}
function count_(rows, keyFn) {
  const m = {};
  rows.forEach((r) => {
    const k = keyFn(r);
    m[k] = (m[k] || 0) + 1;
  });
  return m;
}

/* ---- purchase orders (Purchase Orders row N belongs to Requirements row N) ---- */
function po_() {
  if (MEMO_.po) return MEMO_.po;
  const Q = raw_("requirements"),
    P = raw_("pos"),
    Rc = raw_("receipts"),
    q = ix_(Q),
    p = ix_(P),
    rc = ix_(Rc),
    tk = todayKey_();
  const qBy = new Map(),
    pBy = new Map();
  Q.d.forEach((r) => qBy.set(r[0], r));
  P.d.forEach((r) => pBy.set(r[0], r));
  const rows = Array.from(
      new Set(Q.d.map((r) => r[0]).concat(P.d.map((r) => r[0]))),
    ).sort((a, b) => a - b),
    out = new Map();
  /* One PO can carry the same material for several WOs (one Requirements line each). Each receipt is shared out, not
     copied to every line: first to the line of the WO it was reserved for, then line by line (oldest first) up to each
     line's ordered qty; anything over all ordered qty goes on the last line. Cancelled lines get nothing.
     The same split is shown on Receipts ("Against WO"), so both screens always agree. */
  const A = raw_("allocations"),
    ag = ix_(A),
    resv = {};
  A.d.forEach((r) => {
    const m = /reserved on receipt\s+(\S+)/i.exec(
      String(ag(r, "Remarks") || ""),
    );
    if (!m) return;
    const k = lc_(m[1]);
    (resv[k] = resv[k] || []).push({
      wo: String(ag(r, "WO#")).trim(),
      q: nv_(ag(r, "Allocated Qty")),
    });
  });
  const lines = {},
    share = {},
    split = {},
    got = {};
  rows.forEach((row) => {
    const qr = qBy.get(row),
      pr = pBy.get(row);
    if (!qr || !pr) return;
    const jc = String(p(pr, "JC PO#")).trim();
    if (!jc) return;
    const k = lc_(jc) + "|" + mk_(q(qr, "Material ID")),
      ord = nv_(p(pr, "Ordered Qty"));
    (lines[k] = lines[k] || []).push({
      row: row,
      wo: String(p(pr, "WO#") || q(qr, "WO#")).trim(),
      cap: ord > 0 ? ord : nv_(q(qr, "Required Qty")),
      got: 0,
      off: lc_(p(pr, "Purchase action")) === "cancelled",
    });
    share[row] = 0;
  });
  Rc.d.forEach((r) => {
    const jc = String(rc(r, "JC PO#")).trim(),
      k = lc_(jc) + "|" + mk_(rc(r, "Material ID")),
      q0 = nv_(rc(r, "Recd Qty"));
    got[k] = (got[k] || 0) + q0;
    const rid = lc_(
        blank_(rc(r, "Receipt ID"))
          ? idFor_("receipts", r[0])
          : rc(r, "Receipt ID"),
      ),
      rs = resv[rid] || [],
      parts = [],
      put = (wo, t) => {
        const x = parts.find((y) => y.wo === wo);
        if (x) x.q += t;
        else parts.push({ wo: wo, q: t });
      };
    const L = jc ? lines[k] : null;
    if (!L) {
      let left = q0;
      rs.forEach((x) => {
        const t = Math.min(left, x.q);
        if (t > 0 && x.wo) {
          put(x.wo, t);
          left -= t;
        }
      });
      if (parts.length && left > 0) put("", left);
      split[r[0]] = parts;
      return;
    }
    const live = L.filter((l) => !l.off),
      use = live.length ? live : L,
      give = (l, t) => {
        l.got += t;
        share[l.row] += t;
        put(l.wo, t);
      };
    let left = q0;
    rs.forEach((x) => {
      let want = Math.min(left, x.q);
      use.forEach((l) => {
        if (want <= 0 || !x.wo || lc_(l.wo) !== lc_(x.wo)) return;
        const t = Math.min(want, Math.max(0, l.cap - l.got));
        if (t > 0) {
          give(l, t);
          want -= t;
          left -= t;
        }
      });
    });
    use.forEach((l) => {
      if (left <= 0) return;
      const t = Math.min(left, Math.max(0, l.cap - l.got));
      if (t > 0) {
        give(l, t);
        left -= t;
      }
    });
    if (left > 0) give(use[use.length - 1], left);
    split[r[0]] = parts;
  });
  Object.keys(share).forEach((r) => (share[r] = r2_(share[r])));
  out.rsplit = split;
  rows.forEach((row) => {
    const qr = qBy.get(row) || null,
      pr = pBy.get(row) || null,
      G = (n) => (pr ? String(p(pr, n)) : ""),
      has = !!qr;
    const mat = has ? String(q(qr, "Material ID")) : "",
      jc = G("JC PO#").trim(),
      act = lc_(G("Purchase action")),
      ord = G("Ordered Qty"),
      exp = G("Exp material arrival date");
    const recd =
      !has || !jc
        ? ""
        : share[row] != null
          ? share[row]
          : got[lc_(jc) + "|" + mk_(mat)] || 0;
    const bal =
      !has || !jc ? "" : act === "cancelled" ? 0 : Math.max(0, nv_(ord) - recd);
    const o = {
      row: row,
      has: has,
      mat: mat,
      jc: jc,
      act: act,
      ord: ord,
      exp: exp,
      recd: recd,
      bal: bal,
      vendor: G("Vendor"),
      jcdt: G("JC PO Dt"),
      wo: G("WO#"),
      rate: G("Rate"),
      reqId: has
        ? blank_(q(qr, "Req ID"))
          ? idFor_("requirements", row)
          : String(q(qr, "Req ID"))
        : "",
      qr: qr,
      pr: pr,
    };
    if (has) {
      o.status =
        act === "cancelled"
          ? "Cancelled by purchase"
          : act === "query to inventory"
            ? "Query from purchase"
            : act === "on hold"
              ? "On hold"
              : !jc
                ? "Waiting for purchase"
                : nv_(ord) > 0 && nv_(recd) >= nv_(ord)
                  ? "Received"
                  : nv_(recd) > 0
                    ? "Part received"
                    : "Ordered";
      o.alert =
        act === "cancelled"
          ? "Cancelled"
          : act === "query to inventory"
            ? "Query to Inventory"
            : act === "on hold"
              ? "On hold"
              : jc && nv_(G("Cancelled Qty")) > 0
                ? "Short-closed"
                : !jc
                  ? "Waiting to order"
                  : blank_(o.vendor)
                    ? "Vendor missing"
                    : nv_(ord) === 0
                      ? "Ordered Qty missing"
                      : blank_(exp)
                        ? "Arrival date missing"
                        : dk_(exp) < tk && nv_(bal) > 0
                          ? "Overdue"
                          : nv_(ord) < nv_(q(qr, "Required Qty"))
                            ? "Ordered less than required"
                            : "OK";
    }
    out.set(row, o);
  });
  return (MEMO_.po = out);
}

/* ---- stock (replaces the Stock Summary sheet) ---- */
function stock_() {
  if (MEMO_.stock) return MEMO_.stock;
  const S = new Map(),
    z = (id) => {
      const k = mk_(id);
      let o = S.get(k);
      if (!o)
        S.set(
          k,
          (o = {
            cnt: 0,
            openAny: false,
            open: 0,
            msl: 0,
            rec: 0,
            iss: 0,
            adj: 0,
            al: 0,
            oo: 0,
          }),
        );
      return o;
    };
  const each = (key, fn) => {
    const T = raw_(key),
      g = ix_(T);
    T.d.forEach((r) => fn(r, g));
  };
  each("opening", (r, g) => {
    const o = z(g(r, "Material ID")),
      k = g(r, "Opening Qty (verified)");
    o.cnt++;
    if (!blank_(k)) {
      o.openAny = true;
      o.open += nv_(k);
    }
    o.msl += nv_(g(r, "MSL"));
  });
  each("receipts", (r, g) => {
    z(g(r, "Material ID")).rec += nv_(g(r, "Recd Qty"));
  });
  each("issues", (r, g) => {
    z(g(r, "Material ID")).iss += nv_(g(r, "Issue Qty"));
  });
  each("adjustments", (r, g) => {
    z(g(r, "Material ID")).adj += nv_(g(r, "Signed Qty (+ / -)"));
  });
  each("allocations", (r, g) => {
    if (lc_(g(r, "Allocation status")) === "open")
      z(g(r, "Material ID")).al += nv_(g(r, "Allocated Qty"));
  });
  po_().forEach((o) => {
    if (o.has && o.jc) z(o.mat).oo += nv_(o.bal);
  });
  return (MEMO_.stock = S);
}
/** The Stock Summary line of one material (numbers, '' where the sheet showed blank). */
function stockOf_(id) {
  const o = stock_().get(mk_(id)) || {
    cnt: 0,
    openAny: false,
    open: 0,
    msl: 0,
    rec: 0,
    iss: 0,
    adj: 0,
    al: 0,
    oo: 0,
  };
  const open = o.openAny ? o.open : "",
    onhand = (o.openAny ? o.open : 0) + o.rec - o.iss + o.adj,
    avail = onhand - o.al,
    msl = o.msl === 0 ? "" : o.msl;
  const flag = !o.openAny
    ? "Opening not entered"
    : o.cnt > 1
      ? "Duplicate opening rows"
      : onhand < 0
        ? "NEGATIVE STOCK"
        : msl !== "" && avail + o.oo < msl
          ? "Reorder"
          : "OK";
  return {
    open: open,
    rec: o.rec,
    iss: o.iss,
    adj: o.adj,
    onhand: onhand,
    al: o.al,
    avail: avail,
    oo: o.oo,
    msl: msl,
    flag: flag,
  };
}
/** Available stock of a material, or null if it is not in Materials. */
function availOf_(id) {
  return hasMat_(id)
    ? stockOf_(id).avail + (ISS_WO_ ? allocOpen_(ISS_WO_, id) : 0)
    : null;
}
/* ---------- Reserved (allocated) stock can be issued to its own WO ----------
 * An Open allocation keeps stock aside for one WO: other WOs cannot take it, but an issue TO that WO can.
 * Every issue path (Issue, Issue many, BOM Issue, Requisition issue) checks: free stock + what is reserved for this WO,
 * and then uses up the reservation (allocUse_): the allocation qty goes down, and the row is Closed when all of it is issued. */
var ISS_WO_ = ""; // set only while a BOM action of one WO runs
function allocIdx_() {
  if (MEMO_.allocIdx) return MEMO_.allocIdx;
  const T = raw_("allocations"),
    g = ix_(T),
    m = {};
  T.d.forEach((r) => {
    if (lc_(g(r, "Allocation status")) !== "open") return;
    const k = mk_(g(r, "WO#")) + "|" + mk_(g(r, "Material ID"));
    if (k.length > 1) m[k] = (m[k] || 0) + nv_(g(r, "Allocated Qty"));
  });
  return (MEMO_.allocIdx = m);
}
function allocOpen_(wo, mat) {
  if (blank_(wo) || blank_(mat)) return 0;
  return Math.max(0, allocIdx_()[mk_(wo) + "|" + mk_(mat)] || 0);
}
/** items = [{wo, mat, q}] - throws if free stock + each WO's own reservation does not cover them. */
function issNeedCheck_(items) {
  const by = {};
  items.forEach((x) => {
    const k = mk_(x.mat);
    if (!k) return;
    const o = by[k] || (by[k] = { id: String(x.mat).trim(), q: 0, wo: {} });
    o.q += nv_(x.q);
    const w = mk_(x.wo);
    o.wo[w] = (o.wo[w] || 0) + nv_(x.q);
  });
  const keep = ISS_WO_;
  ISS_WO_ = "";
  try {
    Object.keys(by).forEach((k) => {
      const o = by[k],
        av = getAvailableQty_(o.id);
      if (av === null) throw new Error(o.id + " is not in Materials.");
      let res = 0,
        free = 0;
      Object.keys(o.wo).forEach((w) => {
        const a = allocOpen_(w, o.id),
          use = Math.min(a, o.wo[w]);
        res += use;
        free += o.wo[w] - use;
      });
      if (av + 1e-9 < free)
        throw new Error(
          "Not enough stock for " +
            o.id +
            ": available " +
            Math.max(0, r2_(av)) +
            (res ? " + reserved for this WO " + r2_(res) : "") +
            ", to issue " +
            r2_(o.q) +
            ".",
        );
    });
  } finally {
    ISS_WO_ = keep;
  }
}
/** After an issue: use up the WO's Open allocations of that material (oldest first). Caller holds the lock. */
function allocUse_(items, note) {
  items = (items || []).filter(
    (x) =>
      x &&
      nv_(x.q) > 0 &&
      !blank_(x.wo) &&
      !blank_(x.mat) &&
      allocOpen_(x.wo, x.mat) > 0,
  );
  if (!items.length) return 0;
  const sh = SpreadsheetApp.getActive().getSheetByName(SH.allocations.s);
  if (!sh) return 0;
  const hd = hdrs_(sh).map((x) => x.toLowerCase()),
    C = (n) => hd.indexOf(n),
    f0 = INV_CFG.firstDataRow,
    n = sh.getLastRow() - f0 + 1;
  const iW = C("wo#"),
    iM = C("material id"),
    iQ = C("allocated qty"),
    iS = C("allocation status"),
    iR = C("remarks");
  if (n <= 0 || iW < 0 || iM < 0 || iQ < 0 || iS < 0) return 0;
  const V = sh.getRange(f0, 1, n, hd.length).getValues(),
    dt = fmtDate_(bizDay_(0));
  let ch = 0;
  items.forEach((x) => {
    let q = nv_(x.q);
    for (let k = 0; k < V.length && q > 1e-9; k++) {
      const v = V[k];
      if (
        lc_(v[iS]) !== "open" ||
        mk_(v[iW]) !== mk_(x.wo) ||
        mk_(v[iM]) !== mk_(x.mat)
      )
        continue;
      const have = Number(v[iQ]) || 0;
      if (!(have > 0)) continue;
      const take = Math.min(have, q),
        left = Math.round((have - take) * 1000) / 1000;
      q -= take;
      if (left <= 1e-9) {
        sh.getRange(f0 + k, iS + 1).setValue("Closed");
        v[iS] = "Closed";
      } else {
        sh.getRange(f0 + k, iQ + 1).setValue(left);
        v[iQ] = left;
      }
      if (iR >= 0) {
        const rem = txt_(
          [
            String(v[iR] || "").trim(),
            "Issued " +
              r2_(take) +
              " on " +
              dt +
              (note ? " (" + note + ")" : "") +
              (left > 1e-9 ? ", " + left + " still reserved" : ""),
          ]
            .filter(Boolean)
            .join(" | "),
          500,
        );
        sh.getRange(f0 + k, iR + 1).setValue(rem);
        v[iR] = rem;
      }
      ch++;
    }
  });
  if (ch) {
    MEMO_.allocIdx = null;
    bust_("allocations");
  }
  return ch;
}
/** Open reservations: of one WO (lines to issue) or, without wo, the list of WOs that have any. */
function api_allocWo(t, wo) {
  access_(t, "issues");
  const T = raw_("allocations"),
    g = ix_(T),
    by = {};
  T.d.forEach((r) => {
    if (lc_(g(r, "Allocation status")) !== "open") return;
    const w = String(g(r, "WO#")).trim(),
      m = String(g(r, "Material ID")).trim(),
      q = nv_(g(r, "Allocated Qty"));
    if (!w || !m || !(q > 0)) return;
    if (wo && mk_(w) !== mk_(wo)) return;
    const k = wo ? mk_(m) : mk_(w),
      o =
        by[k] ||
        (by[k] = wo ? { mat: m, q: 0, ids: [] } : { wo: w, n: 0, q: 0 });
    o.q = r2_(o.q + q);
    if (wo) o.ids.push(String(g(r, "Alloc ID") || ""));
    else o.n++;
  });
  if (!wo)
    return Object.keys(by)
      .map((k) => by[k])
      .sort((a, b) =>
        String(a.wo).localeCompare(String(b.wo), undefined, { numeric: true }),
      );
  return Object.keys(by).map((k) => {
    const o = by[k],
      s = hasMat_(o.mat) ? stockOf_(o.mat) : null;
    return {
      mat: o.mat,
      name: matTxt_(o.mat),
      unit: matVal_(o.mat, "Unit"),
      q: o.q,
      free: s ? Math.max(0, r2_(s.avail)) : 0,
      onhand: s ? r2_(s.onhand) : 0,
      ids: o.ids.filter(Boolean),
    };
  });
}
function matTxt_(id) {
  const M = mat_(),
    r = M.map.get(mk_(id));
  if (!r) return "";
  return ["Product", "Finish", "Thickness", "Size", "Brand"]
    .map((h) => (M.cols[h] ? String(r[M.cols[h]] || "").trim() : ""))
    .filter((x) => x && !/^[-.]+$/.test(x))
    .join(" - ");
}
const NUM_ = (v) => (v === "" ? "" : fmtN_(v));

/* ---- the screens ---- */
const VIEW_ = {
  crm: () => ({ h: ["Inquiry ID"], d: [] }), // the CRM draws itself from api_crmData (CRM.gs); the generic table is not used
  accounts: () => accView_(), // Accounts.gs
  inward: () => inwardView_(), // Inward.gs
  sites: () => sitesView_(),
  snags: () => snagsView_(),
  svisits: () => svisitsView_(),
  sexp: () => sexpView_(), // Sites.gs
  bills: () => {
    if (typeof billsView_ !== "function")
      throw new Error(
        "Bills.gs is missing on the server - add a script file named Bills, paste Bills.gs into it, Save and deploy a new version.",
      );
    return billsView_();
  }, // Bills.gs
  payments: () => payView_(), // Accounts.gs
  mreqs: () => (typeof mrView_ === "function" ? mrView_() : raw_("mreqs")), // Requisition.gs
  ctrack: () => (typeof ctView_ === "function" ? ctView_() : { h: [], d: [] }), // Portal.gs
  materials: () => shape_(raw_("materials")),
  vendors: () => shape_(raw_("vendors"), null, (x) => setId_("vendors", x)),
  projects: () => shape_(raw_("projects"), null, (x) => setId_("projects", x)),
  pis: () =>
    Object.assign(
      shape_(raw_("pis"), null, () => {}),
      {
        hide: [
          "Lines",
          "Charges",
          "Points",
          "Terms",
          "Site address",
          "Inquiry ID",
          "Change note",
          "Client ID",
        ],
      },
    ),
  opening: () => {
    const T = raw_("opening"),
      g = ix_(T),
      dup = count_(T.d, (r) => mk_(g(r, "Material ID")));
    return shape_(T, "Material ID", (x) => {
      const id = x.g("Material ID");
      x.s(
        "Check",
        !hasMat_(id)
          ? "Material ID not found"
          : dup[mk_(id)] > 1
            ? "Duplicate Material ID"
            : blank_(x.g("Opening Qty (verified)")) && blank_(x.g("MSL"))
              ? "Enter Opening Qty or MSL"
              : "OK",
      );
    });
  },
  receipts: () => {
    const T = raw_("receipts"),
      g = ix_(T),
      P = raw_("pos"),
      pg = ix_(P),
      pos = new Set(P.d.map((r) => lc_(pg(r, "JC PO#"))).filter(Boolean));
    const dup = count_(
      T.d,
      (r) =>
        lc_(g(r, "Invoice#")) +
        "|" +
        mk_(g(r, "Material ID")) +
        "|" +
        nv_(g(r, "Recd Qty")),
    );
    const SPL = po_().rsplit || {},
      woTxt = (a) =>
        (a || [])
          .filter((y) => y.q > 0)
          .map((y) => (y.wo ? "WO " + y.wo : "No WO") + ": " + fmtN_(r2_(y.q)))
          .join(", ");
    const RSV = rcvReserved_(T, g);
    const V = shape_(
      plus_(T, [
        "Reserved for WO",
        "Vendor",
        "Against WO",
        "Rate",
        "Amount",
        "Rate from",
      ]),
      "Material ID",
      (x) => {
        setId_("receipts", x);
        const id = x.g("Material ID"),
          inv = x.g("Invoice#"),
          jc = x.g("JC PO#");
        x.s("Against WO", woTxt(SPL[x.row]));
        x.s("Reserved for WO", RSV[x.row] || "");
        if (!String(x.g("Vendor") || "").trim() && jc)
          x.s("Vendor", rcvVendor_(jc, id));
        const own = nv_(x.g("Rate")),
          rr = own > 0 ? { rate: own, src: "Invoice rate" } : rcvRate_(jc, id),
          q = nv_(x.g("Recd Qty"));
        x.s("Rate", rr.rate);
        x.s("Amount", rr.rate === "" ? "" : r2_(rr.rate * q));
        x.s("Rate from", rr.src);
        x.s(
          "Check",
          !hasMat_(id)
            ? "Material ID not found"
            : nv_(x.g("Recd Qty")) <= 0
              ? "Qty must be > 0"
              : blank_(inv)
                ? "Invoice missing"
                : dup[lc_(inv) + "|" + mk_(id) + "|" + nv_(x.g("Recd Qty"))] > 1
                  ? "Possible duplicate"
                  : blank_(jc)
                    ? "No JC PO#"
                    : !pos.has(lc_(jc))
                      ? "JC PO# not in Purchase Orders"
                      : "OK",
        );
      },
    );
    return moveCol_(
      moveCol_(V, "Against WO", "Recd Qty"),
      "Reserved for WO",
      "JC PO#",
    );
  },
  issues: () => {
    const T = raw_("issues"),
      g = ix_(T),
      dup = count_(
        T.d,
        (r) =>
          lc_(g(r, "Issue Slip/Challan#")) + "|" + mk_(g(r, "Material ID")),
      );
    return shape_(T, "Material ID", (x) => {
      setId_("issues", x);
      const id = x.g("Material ID"),
        sl = x.g("Issue Slip/Challan#");
      x.s(
        "Check",
        !hasMat_(id)
          ? "Material ID not found"
          : nv_(x.g("Issue Qty")) <= 0
            ? "Qty must be > 0"
            : blank_(sl)
              ? "Slip/Challan# missing"
              : dup[lc_(sl) + "|" + mk_(id)] > 1
                ? "Possible duplicate slip"
                : stockOf_(id).onhand < 0
                  ? "Stock goes negative"
                  : "OK",
      );
    });
  },
  allocations: () =>
    shape_(raw_("allocations"), "Material ID", (x) => {
      setId_("allocations", x);
      const id = x.g("Material ID");
      x.s(
        "Check",
        !hasMat_(id)
          ? "Material ID not found"
          : nv_(x.g("Allocated Qty")) <= 0
            ? "Qty must be > 0"
            : blank_(x.g("Allocation status"))
              ? "Status missing"
              : "OK",
      );
    }),
  adjustments: () =>
    shape_(raw_("adjustments"), "Material ID", (x) => {
      const id = x.g("Material ID");
      x.s(
        "Check",
        !hasMat_(id)
          ? "Material ID not found"
          : nv_(x.g("Signed Qty (+ / -)")) === 0
            ? "Qty missing"
            : blank_(x.g("Reason"))
              ? "Reason missing"
              : blank_(x.g("Approved by"))
                ? "Approval missing"
                : "OK",
      );
    }),
  requirements: () => {
    const P = po_();
    return shape_(raw_("requirements"), "Material ID", (x) => {
      setId_("requirements", x);
      const id = x.g("Material ID"),
        o = P.get(x.row);
      x.s(
        "Available stock",
        blank_(id)
          ? ""
          : hasMat_(id)
            ? stockOf_(id).avail
            : "Not in stock list",
      );
      x.s("Purchase status", o ? o.status : "");
      x.s("JC PO#", o ? o.jc : "");
      x.s("Exp arrival", o ? o.exp : "");
      x.s("Received so far", o ? nv_(o.recd) : 0);
      x.s(
        "Check",
        !hasMat_(id)
          ? "Material ID not found"
          : nv_(x.g("Required Qty")) <= 0
            ? "Qty must be > 0"
            : blank_(x.g("Required by(Date)"))
              ? "Required-by date missing"
              : blank_(x.g("Reason"))
                ? "Reason missing"
                : "OK",
      );
    });
  },
  pos: () => {
    const Q = raw_("requirements"),
      P = raw_("pos"),
      q = ix_(Q),
      PO = po_(),
      empty = P.h.map(() => "");
    const T = {
      h: P.h,
      d: Q.d.map((qr) => {
        const o = PO.get(qr[0]);
        return o && o.pr ? o.pr : [qr[0]].concat(empty);
      }),
    };
    return shape_(plus_(T, ["Amount"]), null, (x) => {
      const o = PO.get(x.row),
        qr = o.qr;
      {
        const oq = nv_(x.g("Ordered Qty")),
          rt = nv_(x.g("Rate"));
        x.s(
          "Amount",
          o.act === "cancelled" && o.jc
            ? 0
            : oq > 0 && rt > 0
              ? r2_(oq * rt)
              : "",
        );
      } // a cancelled line is worth 0
      x.s("Req ID", o.reqId);
      x.s("Req Dt", q(qr, "Req Dt"));
      x.s("Material ID", o.mat);
      mcFill_(x, P.h, o.mat);
      x.s("Required Qty", q(qr, "Required Qty"));
      x.s("Required by", q(qr, "Required by(Date)"));
      x.s("Reason", q(qr, "Reason"));
      if (blank_(x.g("WO#"))) x.s("WO#", q(qr, "WO#")); // the WO number lives on the requirement
      x.s(
        "Available stock",
        blank_(o.mat)
          ? ""
          : hasMat_(o.mat)
            ? stockOf_(o.mat).avail
            : "Not in stock list",
      );
      x.s("Received to date", NUM_(o.recd));
      x.s("Balance", NUM_(o.bal));
      x.s("Alert", o.alert);
    });
  },
  openpos: () => {
    const f = cfgFields_(),
      tk = todayKey_(),
      h = ["JC PO#", "JC PO Dt", "Vendor", "Material ID"].concat(f, [
        "Ordered Qty",
        "Exp arrival",
        "Received to date",
        "Balance",
        "Position",
      ]),
      d = [];
    po_().forEach((o) => {
      if (!o.jc) return;
      const bal = o.has ? o.bal : "",
        recd = o.has ? o.recd : "";
      const pos =
        o.act === "cancelled"
          ? "Cancelled"
          : bal === 0
            ? "Closed"
            : !blank_(o.exp) && dk_(o.exp) < tk
              ? "Overdue"
              : "Open";
      d.push(
        [o.row, o.jc, o.jcdt, o.vendor, o.mat].concat(
          f.map((c) => matVal_(o.mat, c)),
          [o.ord, o.exp, NUM_(recd), NUM_(bal), pos],
        ),
      );
    });
    return { h: h, d: d };
  },
  stock: () => {
    const f = cfgFields_(),
      M = mat_(),
      g = ix_(M.T),
      d = [];
    const h = ["Material ID"].concat(f, [
      "Opening Qty (verified)",
      "Received",
      "Issued",
      "Adjustments (net)",
      "On-hand",
      "Allocated (open)",
      "Available",
      "On order",
      "MSL",
      "Flag",
      "Rate",
      "Stock value",
      "Rate from",
    ]);
    M.T.d.forEach((r) => {
      const id = String(g(r, "Material ID")).trim();
      if (!id) return;
      const s = stockOf_(id),
        rr = rates_()[mk_(id)],
        rt = rr ? rr.rate : "",
        val = rt !== "" && s.onhand > 0 ? r2_(rt * s.onhand) : "";
      d.push(
        [r[0], id].concat(
          f.map((c) => String(g(r, c))),
          [
            NUM_(s.open),
            NUM_(s.rec),
            NUM_(s.iss),
            NUM_(s.adj),
            NUM_(s.onhand),
            NUM_(s.al),
            NUM_(s.avail),
            NUM_(s.oo),
            NUM_(s.msl),
            s.flag,
            rt === "" ? "" : NUM_(rt),
            val === "" ? "" : NUM_(val),
            rr ? rr.src : s.onhand > 0 ? "Rate missing" : "",
          ],
        ),
      );
    });
    return { h: h, d: d };
  },
  prod: () => shape_(raw_("prod"), "Material ID", (x) => prodFill_(x)),
};
/** Available Qty + Stock Check of one BOM line (avail = already known availability, else worked out from stock). */
function prodFill_(x, avail) {
  const id = x.g("Material ID");
  if (blank_(id)) {
    x.s("Available Qty", "");
    x.s("Stock Check", "");
    return;
  }
  const a = !hasMat_(id)
      ? "Not in stock list"
      : typeof avail === "number"
        ? avail
        : stockOf_(id).avail,
    P = nv_(x.g("Order Qty")),
    U = nv_(x.g("Issued Qty"));
  x.s("Available Qty", a);
  const rt = rateOf_(id);
  x.s("Rate", rt);
  x.s("Amount", rt === "" ? "" : Math.round(rt * P * 100) / 100);
  x.s(
    "Stock Check",
    P <= 0
      ? "Enter Order Qty"
      : U > 0 && P - U <= 0
        ? "Issued"
        : !isNum_(a)
          ? a
          : (a >= P - U ? "Available" : "Short by " + fmtN_(P - U - a)) +
            (U > 0 ? " (part issued)" : ""),
  );
}
/* ---- costing: price of a material = its latest purchase rate (by JC PO date), else its standard Rate in Materials ---- */
function rates_() {
  if (MEMO_.rates) return MEMO_.rates;
  const out = {},
    best = {};
  po_().forEach((o) => {
    if (!o.has || !o.jc || o.act === "cancelled" || !(nv_(o.rate) > 0)) return;
    const k = mk_(o.mat),
      d = dk_(o.jcdt),
      b = best[k];
    if (
      !b ||
      (d || 0) > (b.d || 0) ||
      ((d || 0) === (b.d || 0) && o.row > b.row)
    )
      best[k] = {
        d: d,
        row: o.row,
        r: { rate: nv_(o.rate), src: "Latest PO " + o.jc },
      };
  });
  // 1. average cost of the priced stock that came in: opening stock (Opening rate) + every receipt (its invoice Rate, else its PO rate)
  const avg = {},
    add = (k, q, r) => {
      if (!k || !(q > 0) || !(r > 0)) return;
      const a = avg[k] || (avg[k] = { q: 0, v: 0, n: 0 });
      a.q += q;
      a.v += q * r;
      a.n++;
    };
  try {
    const O = raw_("opening"),
      go = ix_(O);
    O.d.forEach((r) =>
      add(
        mk_(go(r, "Material ID")),
        nv_(go(r, "Opening Qty (verified)")),
        nv_(go(r, "Opening rate")),
      ),
    );
  } catch (e) {}
  try {
    const R = raw_("receipts"),
      gr = ix_(R);
    R.d.forEach((r) => {
      const x = rcvRowRate_(gr, r);
      if (x) add(mk_(gr(r, "Material ID")), nv_(gr(r, "Recd Qty")), x.rate);
    });
  } catch (e) {}
  Object.keys(avg).forEach((k) => {
    const a = avg[k];
    out[k] = {
      rate: Math.round((a.v / a.q) * 100) / 100,
      src:
        "Average cost (" +
        a.n +
        " priced " +
        (a.n === 1 ? "entry" : "entries") +
        ")",
    };
  });
  // 2. nothing priced came in yet: the latest PO rate, 3. else the standard rate in Materials
  Object.keys(best).forEach((k) => {
    if (!out[k]) out[k] = best[k].r;
  });
  const T = mat_().T,
    g = ix_(T);
  T.d.forEach((r) => {
    const k = mk_(g(r, "Material ID")),
      v = nv_(g(r, "Rate"));
    if (k && !out[k] && v > 0) out[k] = { rate: v, src: "Standard rate" };
  });
  return (MEMO_.rates = out);
}
/** PO rate of every PO line: 'jc|MATERIAL' -> rate (first priced, not cancelled line). */
function poRates_() {
  if (MEMO_.porates) return MEMO_.porates;
  const m = {};
  po_().forEach((o) => {
    if (!o.has || !o.jc || o.act === "cancelled" || !(nv_(o.rate) > 0)) return;
    const k = lc_(o.jc) + "|" + mk_(o.mat);
    if (!(k in m))
      m[k] = { rate: nv_(o.rate), vendor: String(o.vendor || "").trim() };
  });
  return (MEMO_.porates = m);
}
/** The rate of one receipt row: its own Rate (from the invoice), else the rate on its PO line. null = not priced. */
function rcvRowRate_(g, r) {
  const own = nv_(g(r, "Rate"));
  if (own > 0) return { rate: own, src: "Invoice rate" };
  const jc = String(g(r, "JC PO#")).trim();
  if (!jc) return null;
  const p = poRates_()[lc_(jc) + "|" + mk_(g(r, "Material ID"))];
  return p ? { rate: p.rate, src: "PO " + jc } : null;
}
/** Adds missing header columns at the end of a sheet (e.g. Rate on Receipts, Opening rate on Opening & MSL). */
function ensureCols_(sh, names) {
  const have = hdrs_(sh).map((x) => String(x).toLowerCase()),
    miss = names.filter((n) => have.indexOf(n.toLowerCase()) < 0);
  if (!miss.length) return false;
  const c = hdrs_(sh).length + 1,
    need = c + miss.length - 1;
  if (sh.getMaxColumns() < need)
    sh.insertColumnsAfter(sh.getMaxColumns(), need - sh.getMaxColumns());
  sh.getRange(INV_CFG.headerRow, c, 1, miss.length)
    .setValues([miss])
    .setFontWeight("bold");
  HDR_ = {};
  return true;
}
function rateOf_(id) {
  const r = rates_()[mk_(id)];
  return r ? r.rate : "";
}
/** BOM lines and material cost per WO# (from the BOM tab). */
function woBom_() {
  if (MEMO_.wobom) return MEMO_.wobom;
  const T = raw_("prod"),
    g = ix_(T),
    out = {};
  T.d.forEach((r) => {
    const k = mk_(g(r, "WO#"));
    if (!k) return;
    const o = out[k] || (out[k] = { n: 0, cost: 0, priced: 0 }),
      rt = rateOf_(g(r, "Material ID"));
    o.n++;
    if (rt !== "") {
      o.cost += rt * nv_(g(r, "Order Qty"));
      o.priced++;
    }
  });
  return (MEMO_.wobom = out);
}
VIEW_.rates = () => ({ h: [], d: [], r: rates_() });
VIEW_.wos = () => {
  const B = woBom_();
  return shape_(raw_("wos"), null, (x) => {
    const b = B[mk_(x.g("WO No"))];
    x.s("BOM lines", b ? b.n : 0);
    x.s("Material cost", b && b.priced ? Math.round(b.cost * 100) / 100 : "");
  });
};
/** Who may see prices: Admin, or anyone the admin ticked for the BOM Rate / Amount columns. */
function costOk_(s) {
  return (
    s.m.indexOf("Admin") >= 0 ||
    s.m.indexOf("Production.prod.col:Rate") >= 0 ||
    s.m.indexOf("Production.prod.col:Amount") >= 0
  );
}

/** Material detail columns of a row whose Material ID comes from somewhere else (Purchase Orders). */
function mcFill_(x, heads, id) {
  const cols = mat_().cols;
  heads.forEach((h) => {
    if (h && h in cols) x.s(h, matVal_(id, h));
  });
}
function readLists_() {
  const sh = SpreadsheetApp.getActive().getSheetByName("Lists"),
    v = sh.getDataRange().getDisplayValues(),
    o = {};
  v[0].forEach((h, c) => {
    if (h)
      o[h] = v
        .slice(INV_CFG.headerRow - 1)
        .map((r) => r[c])
        .filter(Boolean);
  });
  return o;
}
function lists_() {
  return (
    cget_("lists") ||
    (function () {
      const o = readLists_();
      cput_("lists", o, 600);
      return o;
    })()
  );
}
function pub_(s) {
  const hideP = typeof crmCfg_ === "function" && crmCfg_().hideProj;
  const o = {};
  Object.keys(SH).forEach((k) => {
    const d = SH[k];
    if (d.off || (k === "crm" && typeof crmCfg_ !== "function")) return;
    if (can_(s, k))
      o[k] = {
        hid: k === "projects" && hideP ? 1 : undefined,
        t: d.t,
        g: d.g,
        add:
          (k === "issues" && issViaMr_()) || !canNew_(s, k) ? undefined : d.add,
        edit: canEdit_(s, k) ? d.edit : undefined,
        cn: canNew_(s, k) ? 1 : 0,
        ce: canEdit_(s, k) ? 1 : 0,
        cr: newable_(k) ? 1 : 0,
        ed: editable_(k) ? 1 : 0,
        cane: EDITX.indexOf(k) >= 0 ? 1 : 0,
        act: d.act && canAct_(s, k) ? 1 : 0,
        del: canDel_(s, k) ? 1 : 0,
        by: d.by || null,
        x: d.x || null,
        nw: d.x ? (canX_(s, k, "new") ? 1 : 0) : 0,
        ew: d.x ? (canX_(s, k, "edit") ? 1 : 0) : 0,
        cols:
          k === "prod" && s.m.indexOf("Admin") >= 0 ? prodExtraCols_() : null,
        delAll: canDel_(s, k) && s.m.indexOf("Admin") >= 0 ? 1 : 0,
        cand: DELETABLE.indexOf(k) >= 0 || k === "crm" ? 1 : 0,
        po: k === "receipts" ? rcvRule_() : undefined,
        af: k === "receipts" ? (rcvAuto_() ? 1 : 0) : undefined,
        wor: k === "issues" ? issRule_() : undefined,
        ro: !d.add && !d.edit && !d.act,
      };
  });
  return o;
}

/* ---------- reads ---------- */
/** Version stamp of the Materials list (changes whenever any material changes). */
function matsVer_(m) {
  return Utilities.base64EncodeWebSafe(
    Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, JSON.stringify(m.d)),
  ).slice(0, 22);
}
/** mv = the Materials version the browser already holds: if it is current, the 2,000+ materials are not sent again. */
/** Red count on Open POs: purchase orders (JC PO#) that still have material to come (Open or Overdue lines). */
function openPoCount_(T) {
  const ji = T.h.indexOf("JC PO#") + 1,
    pi = T.h.indexOf("Position") + 1,
    set = {};
  if (!ji || !pi) return null;
  T.d.forEach((r) => {
    if (/^(open|overdue)$/i.test(String(r[pi]))) set[String(r[ji]).trim()] = 1;
  });
  return Object.keys(set).length;
}
function boot_(s, mv) {
  const u = userRow_(usersSheet_(), s.u),
    v = list_("vendors"),
    pc = cget_("t_pos"),
    bc = canAct_(s, "prod") ? cget_("t_prod") : null;
  const ni = v.h.indexOf("Vendor Name") + 1,
    ai = v.h.indexOf("Active") + 1;
  let badge = null;
  if (pc && can_(s, "pos")) {
    const vi = pc.h.indexOf("Purchase action") + 1;
    badge = pc.d.filter((r) => vi && !r[vi]).length;
  }
  let opb = null;
  if (can_(s, "openpos")) {
    try {
      opb = openPoCount_(cget_("t_openpos") || list_("openpos"));
    } catch (e) {
      opb = null;
    }
  }
  let dord = "dmy";
  try {
    if (
      /^en_(US|PH)|^en$/.test(SpreadsheetApp.getActive().getSpreadsheetLocale())
    )
      dord = "mdy";
  } catch (e) {
    /* default */
  }
  const mats = list_("materials"),
    matsV = matsVer_(mats);
  return {
    u: s.u,
    m: s.m,
    dord: dord,
    tz: BIZ_TZ,
    cfg: pub_(s),
    lists: lists_(),
    mats: mv && mv === matsV ? null : mats,
    matsV: matsV,
    photo: u ? u.r[5] || "" : "",
    vendors: v.d
      .filter((r) => !ai || !/^no$/i.test(r[ai]))
      .map((r) => r[ni])
      .filter(Boolean),
    badge: {
      ctrack:
        typeof ctBadge_ === "function" && can_(s, "ctrack")
          ? (() => {
              try {
                return ctBadge_();
              } catch (e) {
                return null;
              }
            })()
          : null,
      mreqs:
        typeof mrBadge_ === "function" && can_(s, "mreqs")
          ? (() => {
              try {
                return mrBadge_(s).n;
              } catch (e) {
                return null;
              }
            })()
          : null,
      pos: badge,
      openpos: opb,
      prod: bc ? newBoms_(bc) : null,
      wos: can_(s, "wos")
        ? (() => {
            try {
              return projClosed_().length + woNeedNo_().length;
            } catch (e) {
              return null;
            }
          })()
        : null,
    },
    dash: dashList_(s),
    issViaMr: issViaMr_(),
    links:
      typeof linksFor_ === "function"
        ? (() => {
            try {
              return linksFor_(s);
            } catch (e) {
              return null;
            }
          })()
        : null,
    woCols: can_(s, "wos") ? colDefs_("wos") : [],
  };
}
/** Published WOs that still have a line inventory has not acted on (no Action Status, nothing issued) - the BOM menu count. */
function newBoms_(tb) {
  const h = tb.h,
    w = h.indexOf("WO#") + 1,
    st = h.indexOf("WO Status") + 1,
    a = h.indexOf("Action Status") + 1,
    q = h.indexOf("Issued Qty") + 1,
    set = {};
  if (!w || !a) return null;
  const held = woHeld_();
  tb.d.forEach((r) => {
    if (st && !/^published$/i.test(String(r[st]).trim())) return;
    if (held[mk_(r[w])]) return;
    if (String(r[a]).trim() || (q && Number(r[q]) > 0)) return;
    const k = String(r[w]).trim();
    if (k) set[k] = 1;
  });
  return Object.keys(set).length;
}
function api_boot(t, mv) {
  return boot_(ses_(t), mv);
}
/** Adds the "Project No" column to Production Information (right after WO#) the first time it is needed. */
function ensureProd_(held) {
  const c = CacheService.getScriptCache();
  if (c.get("prodcols")) return;
  (held
    ? function (f) {
        f();
      }
    : locked_)(function () {
    const sh = SpreadsheetApp.getActive().getSheetByName(
      INV_CFG.productionSheet,
    );
    let changed = false;
    if (!headerIndex_(sh, "Project No")) {
      const wo = headerIndex_(sh, INV_CFG.woHeader) || 1;
      sh.insertColumnAfter(wo);
      sh.getRange(INV_CFG.headerRow, wo + 1).setValue("Project No");
      try {
        sh.getRange(1, wo, sh.getMaxRows(), 1).copyTo(
          sh.getRange(1, wo + 1, sh.getMaxRows(), 1),
          SpreadsheetApp.CopyPasteType.PASTE_FORMAT,
          false,
        );
        sh.getRange(1, wo + 1).setValue("");
      } catch (e) {
        /* look only */
      }
      changed = true;
    }
    HDR_ = {};
    ["WO Status", "Created by"].forEach((n) => {
      // publish workflow: helper columns at the far right
      if (headerIndex_(sh, n)) return;
      const col = sh.getLastColumn() + 1;
      if (col > sh.getMaxColumns())
        sh.insertColumnsAfter(sh.getMaxColumns(), col - sh.getMaxColumns());
      sh.getRange(INV_CFG.headerRow, col).setValue(n);
      const src = headerIndex_(sh, PROD_CFG.actionStatus);
      try {
        if (src) {
          sh.getRange(1, src, sh.getMaxRows(), 1).copyTo(
            sh.getRange(1, col, sh.getMaxRows(), 1),
            SpreadsheetApp.CopyPasteType.PASTE_FORMAT,
            false,
          );
          sh.getRange(1, col).setValue("Auto (Publish)");
        }
      } catch (e) {
        /* look only */
      }
      changed = true;
    });
    if (changed) bust_("prod");
    c.put("prodcols", "1", 21600);
  });
}
/** Draft WOs are visible only to the person who created them. Rows with no status (older data) count as published. */
/** BOM team = Admins + everyone who may create BOMs (Users: Production.prod.new). They see, edit and publish each other's drafts. */
function draftTeam_(s) {
  return (s.m || []).indexOf("Admin") >= 0 || canX_(s, "prod", "new");
}
function draftMine_(s, by) {
  return (
    String(by || "").toLowerCase() === String(s.u).toLowerCase() ||
    draftTeam_(s)
  );
}
function visibleProd_(t, tbl) {
  const s = ses_(t),
    me = String(s.u).toLowerCase(),
    si = tbl.h.indexOf("WO Status") + 1,
    ci = tbl.h.indexOf("Created by") + 1,
    wi = tbl.h.indexOf("WO#") + 1;
  // Inventory (everyone who cannot create BOMs) sees a BOM only once accounts have given its WO No
  const held =
    s.m.indexOf("Admin") >= 0 || canX_(s, "prod", "new") ? {} : woHeld_();
  if (!si) return tbl;
  const team = draftTeam_(s);
  return {
    h: tbl.h,
    d: tbl.d.filter(
      (r) =>
        (!/^draft$/i.test(r[si]) ||
          team ||
          (ci && String(r[ci]).toLowerCase() === me)) &&
        !(wi && held[mk_(r[wi])]),
    ),
  };
}
function api_list_x_(t, key, fresh) {
  access_(t, key);
  if (key === "prod") ensureProd_();
  /* Admin's Refresh = read the sheets again (a change typed straight into the Google Sheet shows at once, for everyone).
     Only this screen's sheets are re-read, and only on an Admin's click - everyone else keeps the fast cache. */
  if (fresh && (ses_(t).m || []).indexOf("Admin") >= 0) {
    const deps = (VIEW_RAW[key] || [key]).concat(
      key === "prod"
        ? ["wos", "accounts", "payments"]
        : key === "accounts" || key === "payments"
          ? ["wos", "projects"]
          : key === "crm"
            ? ["accounts", "wos"]
            : [],
    );
    try {
      bust_(deps.filter((k, i) => deps.indexOf(k) === i && SH[k]));
    } catch (e) {
      /* the cached copy still works */
    }
  }
  const r = list_(key, !!fresh);
  if (key === "prod") return prodView_(ses_(t), visibleProd_(t, r));
  if (key === "wos" && !costOk_(ses_(t))) {
    const i = r.h.indexOf("Material cost");
    if (i >= 0)
      return {
        h: r.h.filter((x, j) => j !== i),
        d: r.d.map((row) => row.filter((x, j) => j !== i + 1)),
      };
  }
  return r;
}

function api_dash_x_(t) {
  const s = ses_(t),
    out = { k: {}, flags: {} };
  if (!dashOk_(s, "home")) return out;
  if (can_(s, "stock")) {
    const st = list_("stock"),
      fi = st.h.indexOf("Flag") + 1,
      av = st.h.indexOf("Available") + 1;
    out.k["Materials"] = st.d.length;
    out.k["Reorder items"] = st.d.filter((r) => /reorder/i.test(r[fi])).length;
    out.k["Out of stock"] = st.d.filter(
      (r) => av && r[av] !== "" && Number(r[av]) <= 0,
    ).length;
    st.d.forEach((r) => {
      const f = r[fi] || "-";
      out.flags[f] = (out.flags[f] || 0) + 1;
    });
    const vi = st.h.indexOf("Stock value") + 1;
    if (vi)
      out.k["Inventory value (Rs)"] = Math.round(
        st.d.reduce((a, r) => a + (Number(r[vi]) || 0), 0),
      );
  }
  if (can_(s, "pos")) {
    const P = list_("pos"),
      ai = P.h.indexOf("Amount") + 1,
      ac = P.h.indexOf("Purchase action") + 1;
    if (ai)
      out.k["Purchase value (Rs)"] = Math.round(
        P.d.reduce(
          (a, r) => a + (ac && /cancel/i.test(r[ac]) ? 0 : Number(r[ai]) || 0),
          0,
        ),
      );
  }
  if (can_(s, "receipts")) {
    const R = list_("receipts"),
      ai = R.h.indexOf("Amount") + 1;
    if (ai)
      out.k["Received value (Rs)"] = Math.round(
        R.d.reduce((a, r) => a + (Number(r[ai]) || 0), 0),
      );
  }
  if (can_(s, "requirements"))
    out.k["Requirements"] = list_("requirements").d.length;
  if (can_(s, "openpos")) out.k["Open POs"] = list_("openpos").d.length;
  if (can_(s, "prod")) {
    const p = visibleProd_(t, list_("prod")),
      c = p.h.indexOf("Stock Check") + 1;
    out.k["BOM lines"] = p.d.length;
    out.k["Lines short of stock"] = p.d.filter((r) =>
      /^Short/.test(r[c]),
    ).length;
    // WO-wise summary (newest WO first)
    const ix = (n) => p.h.indexOf(n) + 1,
      wI = ix("WO#"),
      pI = ix("Project No"),
      dI = ix("WO Dt"),
      qI = ix("Order Qty"),
      iI = ix("Issued Qty"),
      sI = ix("WO Status");
    const m = {},
      order = [];
    p.d.forEach((r) => {
      const w = String(r[wI] || "").trim();
      if (!w) return;
      let o = m[w];
      if (!o) {
        o = m[w] = {
          wo: w,
          project: "",
          dt: "",
          lines: 0,
          issued: 0,
          part: 0,
          short: 0,
          draft: 0,
          last: 0,
        };
        order.push(o);
      }
      o.lines++;
      o.last = Math.max(o.last, r[0]);
      if (!o.project && pI) o.project = r[pI];
      if (!o.dt && dI) o.dt = r[dI];
      const q = Number(r[qI]) || 0,
        iq = iI ? Number(r[iI]) || 0 : 0;
      if (q > 0 && iq >= q) o.issued++;
      else if (iq > 0) o.part++;
      if (/^Short/.test(r[c])) o.short++;
      if (sI && /^draft$/i.test(r[sI])) o.draft++;
    });
    out.k["BOM WOs"] = order.length;
    out.wos = order.sort((a, b) => b.last - a.last).slice(0, 300);
  }
  return out;
}

/* ---------- writes ---------- */
function conv_(type, v) {
  v = typeof v === "string" ? v.trim() : v;
  if (v === "" || v == null) return null;
  if (type === "n") return num_(v);
  if (type === "d") return date_(v);
  return txt_(v);
}
/** u:<Header> = choose from the values already used in that Materials column (e.g. Stage). */
function uniq_(h) {
  const m = list_("materials"),
    i = m.h.indexOf(h) + 1;
  return i
    ? Array.from(
        new Set(
          m.d
            .map((r) => String(r[i] || "").trim())
            .filter((x) => x && x !== "-"),
        ),
      ).sort()
    : [];
}
function vals_(fields, o) {
  const v = {};
  fields.forEach((f) => {
    let x = conv_(f[1], o[f[0]]);
    if (x === null && f[3] != null) x = f[3]; // default (e.g. Rule GENERAL, Active TRUE)
    if (
      x !== null &&
      /^u:/.test(f[1]) &&
      uniq_(f[1].slice(2)).indexOf(String(x)) < 0
    )
      throw new Error(f[0] + " must be picked from the list.");
    if (
      x !== null &&
      /^o:/.test(f[1]) &&
      f[1].slice(2).split("|").indexOf(String(x)) < 0
    )
      throw new Error(
        f[0] + " must be one of: " + f[1].slice(2).split("|").join(", "),
      );
    if (x === null) {
      if (f[2]) throw new Error(f[0] + " is required.");
    } else v[f[0]] = x;
  });
  return v;
}

/** Few service calls: one header read, then one setValues per run of neighbouring columns. opt = keys written only if the header exists. */
function fastWrite_(sh, row, values, opt) {
  const h = hdrs_(sh).map((x) => x.toLowerCase());
  const cells = [];
  Object.keys(values).forEach((k) => {
    const c = h.indexOf(k.toLowerCase()) + 1;
    if (!c) throw new Error(sh.getName() + " is missing header: " + k);
    cells.push([c, values[k]]);
  });
  Object.keys(opt || {}).forEach((k) => {
    const c = h.indexOf(k.toLowerCase()) + 1;
    if (c) cells.push([c, opt[k]]);
  });
  cells.sort((a, b) => a[0] - b[0]);
  const done = [];
  try {
    for (let i = 0; i < cells.length; ) {
      let j = i;
      while (j + 1 < cells.length && cells[j + 1][0] === cells[j][0] + 1) j++;
      const rg = sh.getRange(row, cells[i][0], 1, j - i + 1);
      rg.setValues([cells.slice(i, j + 1).map((x) => x[1])]);
      done.push(rg.getA1Notation());
      i = j + 1;
    }
  } catch (e) {
    // all-or-nothing: never leave half a row behind
    if (done.length)
      try {
        sh.getRangeList(done).clearContent();
      } catch (x) {
        /* ignore */
      }
    throw new Error(writeErr_(e));
  }
}
function writeErr_(e) {
  const m = String((e && e.message) || e);
  return /data validation/i.test(m)
    ? "The sheet rejected a value (dropdown rule). Nothing was saved - please try again in a moment."
    : m;
}
function api_add_x_(t, key, o) {
  const d = access_(t, key);
  if (key === "issues" && issViaMr_()) throw new Error(ISS_MR_MSG);
  if (!d.add) throw new Error("This screen is read only.");
  needNE_(t, key, false);
  const v = vals_(d.add, o),
    me = String(ses_(t).u); // checks that need no lock run first
  if (key === "opening") {
    if (!new Set(list_("materials").d.map((r) => r[1])).has(v["Material ID"]))
      throw new Error("Material ID is not in the Materials master.");
    if (v["Opening Qty (verified)"] == null && v["MSL"] == null)
      throw new Error("Enter an Opening Qty or an MSL.");
    openingChecks_(v);
  }
  if (v["Material ID"] && !hasMat_(v["Material ID"]))
    throw new Error("Material ID is not in the Materials master.");
  if (key === "receipts") {
    rcvPoCheck_([{ id: v["Material ID"], jc: v["JC PO#"] }]);
    v["Vendor"] = rcvVendorFor_(
      ses_(t),
      v["JC PO#"],
      v["Vendor"],
      "",
      v["Material ID"],
    );
    rcvVendorCol_();
  }
  if (key === "issues") issueWoCheck_(v["WO#"]);
  return locked_(function () {
    const sh =
      key === "projects"
        ? projSheet_()
        : SpreadsheetApp.getActive().getSheetByName(d.s);
    if (key === "receipts" && v["Rate"] != null) ensureCols_(sh, ["Rate"]);
    if (key === "opening" && v["Opening rate"] != null)
      ensureCols_(sh, ["Opening rate"]);
    if (key === "issues")
      issNeedCheck_([
        { wo: v["WO#"], mat: v["Material ID"], q: v["Issue Qty"] },
      ]); // free stock + what is reserved for this WO
    if (key === "opening") {
      // one row per material (checked under the lock so two people cannot both add it)
      const mat = v["Material ID"];
      const c = headerIndex_(sh, "Material ID"),
        ids = sh
          .getRange(
            INV_CFG.firstDataRow,
            c,
            Math.max(1, sh.getLastRow() - INV_CFG.firstDataRow + 1),
            1,
          )
          .getValues();
      if (ids.some((r) => String(r[0]).trim() === mat))
        throw new Error(
          mat + " already has a row here - use Edit on that row.",
        );
      if (!v["Verified by"]) v["Verified by"] = me;
      if (!v["Verified on"]) v["Verified on"] = today_();
    }
    if (d.by) v[d.by] = me; // Received by / Issued by = the person logged in (cannot be typed)
    if (key === "projects") projRules_(sh, 0, v);
    if (key === "prod") ensureProd_(true);
    if (key === "materials") matDupCheck_(v); // the same material (every column the same) cannot be added twice
    const r = nextEmptyRow_(sh, d.k);
    const ido = idOpt_(key);
    fastWrite_(
      sh,
      r,
      v,
      Object.assign(ido, key === "prod" ? { Date: today_() } : {}),
    ); // IDs are written as plain values
    touch_(key, r);
    let out = "ok";
    if (key === "materials") {
      generateMaterialIds_([r]);
      out = sh.getRange(r, 1).getDisplayValue() || "ok";
    }
    if (key === "projects" && ido["Inquiry ID"]) out = ido["Inquiry ID"]; // the browser attaches the picked files to it
    const also = [key];
    if (key === "requirements") {
      poStamp_([
        { row: r, id: ido["Req ID"], dt: v["Req Dt"], mat: v["Material ID"] },
      ]);
      also.push("pos");
    }
    if (
      key === "issues" &&
      allocUse_(
        [{ wo: v["WO#"], mat: v["Material ID"], q: v["Issue Qty"] }],
        ido["Issue ID"],
      )
    )
      also.push("allocations");
    bust_(also);
    return out;
  });
}
/** Empties the purchase fields of the Purchase Orders rows that belong to these Requirements rows. */
function clearPo_(rows) {
  if (!rows.length) return;
  const sh = SpreadsheetApp.getActive().getSheetByName(SH.pos.s),
    max = sh.getMaxRows();
  const hd = hdrs_(sh).map((x) => x.toLowerCase());
  const cols = SH.pos.edit
    .map((f) => hd.indexOf(f[0].toLowerCase()) + 1)
    .filter(Boolean)
    .concat([hd.indexOf("wo#") + 1])
    .filter(Boolean)
    .sort((a, b) => a - b);
  const a1 = [];
  runs_(rows.filter((r) => r <= max)).forEach((ru) =>
    runs_(cols).forEach((cr) =>
      a1.push(
        sh
          .getRange(ru[0], cr[0], ru[1] - ru[0] + 1, cr[1] - cr[0] + 1)
          .getA1Notation(),
      ),
    ),
  );
  for (let i = 0; i < a1.length; i += 400)
    sh.getRangeList(a1.slice(i, i + 400)).clearContent();
}

function openingChecks_(v) {
  ["Opening Qty (verified)", "MSL", "Opening rate"].forEach((k) => {
    if (v[k] != null && v[k] !== "" && Number(v[k]) < 0)
      throw new Error(k + " cannot be negative.");
  });
}

function api_edit_x_(t, key, row, o) {
  const d = access_(t, key);
  if (!d.edit) throw new Error("This screen cannot be edited.");
  if (!canEdit_(ses_(t), key))
    throw new Error(
      "You do not have permission to edit " +
        d.t +
        ". Ask the Admin to tick it in Users.",
    );
  row = Number(row);
  if (!(row >= INV_CFG.firstDataRow)) throw new Error("Bad row.");
  const v = vals_(d.edit, o),
    orig = o && typeof o._orig === "object" ? o._orig : null;
  return locked_(function () {
    const sh = SpreadsheetApp.getActive().getSheetByName(d.s);
    if (key === "opening") ensureCols_(sh, ["Opening rate"]);
    sameRow_(key, row, o && o._fp);
    if (orig)
      changedCheck_(
        sh,
        row,
        d.edit.map((f) => f[0]),
        orig,
      );
    if (d.clearable) {
      // a blank box means "clear this value"
      if (!String(sh.getRange(row, headerIndex_(sh, d.k)).getValue()).trim())
        throw new Error("That row no longer exists - reload the screen.");
      d.edit.forEach((f) => {
        if (o[f[0]] === "" && !(f[0] in v)) v[f[0]] = "";
      });
    }
    if (key === "projects") projRules_(sh, row, v);
    editGuard_(key, sh, row, v, ses_(t));
    if (key === "opening") {
      openingChecks_(v);
      if (!v["Verified by"]) v["Verified by"] = String(ses_(t).u);
      if (!v["Verified on"]) v["Verified on"] = today_();
    }
    fastWrite_(sh, row, v);
    touch_(key, row);
    bust_(key);
    return "ok";
  });
}

/* ---------- Admin: add / delete columns ---------- */
const COL_SCREENS = { projects: "New Project", wos: "Work Orders" };
function colList_(key) {
  const fixed = key === "projects" ? PROJ_KEEP : [];
  return colDefs_(key).map((c) => ({
    n: c.n,
    t: c.t,
    o: c.o || "",
    r: c.r ? 1 : 0,
    keep: fixed.indexOf(c.n) >= 0 ? 1 : 0,
  }));
}
function api_colsGet(t, key) {
  admin_(t);
  if (!COL_SCREENS[key])
    throw new Error("Columns cannot be changed on this screen.");
  return {
    cols: colList_(key),
    base: key === "wos" ? WO_HEAD : PROJ_AUTO.concat([PROJ_BY]),
  };
}
function colSheet_(key) {
  return key === "projects" ? projSheet_() : woSheet_();
}
function api_colAdd(t, key, c, rid) {
  return timed_(rid, () => {
    admin_(t);
    if (!COL_SCREENS[key])
      throw new Error("Columns cannot be changed on this screen.");
    c = c || {};
    const n = String(c.n || "")
        .replace(/\s+/g, " ")
        .trim(),
      ty = String(c.t || "t");
    if (n.length < 2 || n.length > 40)
      throw new Error("Column name: 2 to 40 characters.");
    if (/[|<>\\]/.test(n) || /^(_|row$)/i.test(n))
      throw new Error("Column name cannot contain | < > \\");
    if (!COL_TYPES[ty]) throw new Error("Pick a column type.");
    const opts =
      ty === "o"
        ? String(c.o || "")
            .split(/[,\n|]/)
            .map((x) => x.trim())
            .filter(Boolean)
        : [];
    if (ty === "o" && opts.length < 2)
      throw new Error(
        "A dropdown needs at least 2 choices (separate them with commas).",
      );
    return locked_(function () {
      const sh = colSheet_(key),
        have = hdrs_(sh).map((x) => x.toLowerCase());
      if (
        have.indexOf(n.toLowerCase()) >= 0 ||
        (key === "wos" &&
          WO_HEAD.some((x) => x.toLowerCase() === n.toLowerCase())) ||
        PROJ_AUTO.concat([PROJ_BY, PROJ_FILES]).some(
          (x) => x.toLowerCase() === n.toLowerCase(),
        )
      )
        throw new Error('There is already a column called "' + n + '".');
      const list = colDefs_(key).slice();
      list.push({ n: n, t: ty, o: opts.join("|"), r: c.r ? 1 : 0 });
      // the sheet: new column at the end (New Project: just before the app's Work Order column)
      let at = have.filter(String).length + 1;
      if (key === "projects") {
        const w = have.indexOf("work order") + 1;
        if (w) {
          sh.insertColumnBefore(w);
          at = w;
        }
      }
      if (at > sh.getMaxColumns())
        sh.insertColumnsAfter(sh.getMaxColumns(), at - sh.getMaxColumns());
      sh.getRange(1, at).setValue(key === "projects" ? "Sales" : "Work order");
      sh.getRange(INV_CFG.headerRow, at).setValue(n).setFontWeight("bold");
      HDR_ = {};
      colSave_(key, list);
      bust_(key);
      return { cols: colList_(key), cfg: colCfg_(key) };
    });
  });
}
function api_colDel(t, key, name, rid) {
  return timed_(rid, () => {
    admin_(t);
    if (!COL_SCREENS[key])
      throw new Error("Columns cannot be changed on this screen.");
    name = String(name || "").trim();
    if (key === "projects" && PROJ_KEEP.indexOf(name) >= 0)
      throw new Error(
        name +
          " cannot be deleted - closed inquiries need it to reach Work Orders.",
      );
    return locked_(function () {
      const list = colDefs_(key).slice(),
        i = list.findIndex((c) => c.n === name);
      if (i < 0)
        throw new Error(
          'Column "' + name + '" was not found (it may be a built-in column).',
        );
      const sh = colSheet_(key),
        c = hdrs_(sh).indexOf(name) + 1;
      if (c) sh.deleteColumn(c); // removes the column and everything in it
      list.splice(i, 1);
      HDR_ = {};
      colSave_(key, list);
      bust_(key);
      return { cols: colList_(key), cfg: colCfg_(key) };
    });
  });
}
/** What the browser needs after a column change (so the form updates without a reload). */
function colCfg_(key) {
  return key === "projects"
    ? { add: SH.projects.add, edit: SH.projects.edit }
    : { woCols: colDefs_("wos") };
}

/* ---------- delete ----------
 * "Delete" removes the whole row from the sheet, so the rows below move up and there are no blank gaps;
 * new entries always go after the last row. Because row numbers move, every delete / edit / BOM action first checks
 * (sameRow_) that the row is still the one the person was looking at. */
/** Empties rows without removing them (used by "Delete all"). */
function clearRows_(sh, first, n) {
  const lc = sh.getLastColumn();
  if (n < 1 || lc < 1) return 0;
  const rg = sh.getRange(first, 1, n, lc),
    f = rg.getFormulas(),
    v = rg.getValues(),
    a1 = [];
  let rows = 0;
  v.forEach((r, i) => {
    if (r.some((x, c) => !f[i][c] && x !== "" && x !== null)) rows++;
  });
  for (let c = 0; c < lc; c++) {
    let st = -1;
    for (let i = 0; i <= n; i++) {
      const hit = i < n && !f[i][c] && v[i][c] !== "" && v[i][c] !== null;
      if (hit && st < 0) st = i;
      else if (!hit && st >= 0) {
        a1.push(sh.getRange(first + st, c + 1, i - st, 1).getA1Notation());
        st = -1;
      }
    }
  }
  for (let i = 0; i < a1.length; i += 400)
    sh.getRangeList(a1.slice(i, i + 400)).clearContent();
  return rows;
}
/** Deletes whole rows, bottom first so the row numbers above stay valid. A sheet must keep one row under the headers. */
function dropRows_(sh, rows) {
  rows = rows.filter((r) => r >= INV_CFG.firstDataRow && r <= sh.getMaxRows());
  if (!rows.length) return 0;
  rows = rows.filter((r, i) => rows.indexOf(r) === i);
  if (sh.getMaxRows() - rows.length < INV_CFG.firstDataRow)
    sh.insertRowsAfter(sh.getMaxRows(), 100);
  const ru = runs_(rows);
  if (ru.length > 3) {
    // many separate rows: one read + one write instead of a deleteRows call per gap
    const lo = ru[0][0],
      last = Math.max(sh.getLastRow(), ru[ru.length - 1][1]),
      w = sh.getLastColumn(),
      rg = sh.getRange(lo, 1, last - lo + 1, w);
    const f = rg.getFormulas();
    if (!f.some((r) => r.some((x) => x))) {
      // plain values only (a formula would shift wrongly)
      const del = new Set(rows),
        v = rg.getValues(),
        keep = v.filter((r, i) => !del.has(lo + i));
      if (keep.length) sh.getRange(lo, 1, keep.length, w).setValues(keep);
      sh.deleteRows(lo + keep.length, v.length - keep.length); // the now-empty tail, in one call
      return rows.length;
    }
  }
  ru.reverse().forEach((x) => sh.deleteRows(x[0], x[1] - x[0] + 1));
  return rows.length;
}
/** The columns that identify a row on screen (sent by the browser as fp = {header: value}). */
const FP_NAMES = [
  "PI No",
  "WO No",
  "Inquiry ID",
  "Client Name",
  "Req ID",
  "Receipt ID",
  "Issue ID",
  "Alloc ID",
  "Vendor ID",
  "Vendor Name",
  "Material ID",
  "WO#",
  "Req Dt",
  "Receipt Dt",
  "Issue Dt",
  "Alloc Dt",
  "Adj Dt",
];
/** Refuses when the sheet row is no longer the row the person saw (someone deleted a row above it in the meantime). */
function sameRow_(key, row, fp, pre) {
  if (!fp || typeof fp !== "object") return;
  const src = key === "pos" ? "requirements" : key,
    sh = SpreadsheetApp.getActive().getSheetByName(SH[src].s),
    hd = hdrs_(sh);
  let raw, disp;
  if (pre) {
    raw = pre.raw;
    disp = pre.disp;
  } else {
    if (row > sh.getMaxRows())
      throw new Error(
        "CHANGED: That row no longer exists - the screen has been reloaded. Please try again.",
      );
    const rg = sh.getRange(row, 1, 1, hd.length);
    raw = rg.getValues()[0];
    disp = rg.getDisplayValues()[0];
  }
  const norm = (x) =>
    String(x == null ? "" : x)
      .trim()
      .replace(/\s+/g, " ")
      .toLowerCase();
  const bad = Object.keys(fp).filter((n) => {
    if (FP_NAMES.indexOf(n) < 0 || (key === "pos" && n === "WO#")) return false;
    const i = hd.indexOf(n);
    if (i < 0) return false;
    const now = raw[i] instanceof Date ? fmtDate_(raw[i]) : disp[i];
    if (IDS[src] && n === IDS[src][0] && blank_(now)) return false; // old row without a stored ID
    return norm(now) !== norm(fp[n]);
  });
  if (bad.length)
    throw new Error(
      "CHANGED: The list changed (someone added or deleted rows) - the screen has been reloaded. Please try again.",
    );
}
function api_delete_x_(t, key, rows) {
  const d = access_(t, key),
    s = ses_(t);
  if (!canDel_(s, key))
    throw new Error("You do not have permission to delete on " + d.t + ".");
  const fps = {};
  rows = (Array.isArray(rows) ? rows : [rows])
    .map((x) => {
      if (x && typeof x === "object") {
        fps[Number(x.r)] = x.fp;
        return Number(x.r);
      }
      return Number(x);
    })
    .filter((r) => r >= INV_CFG.firstDataRow);
  if (!rows.length) throw new Error("Nothing selected.");
  if (rows.length > 500) throw new Error("Delete at most 500 rows at a time.");
  return locked_(function () {
    const sh = SpreadsheetApp.getActive().getSheetByName(d.s),
      max = sh.getMaxRows();
    rows = rows.filter((r) => r <= max);
    const adm = s.m.indexOf("Admin") >= 0;
    if (key === "requirements" && !adm) {
      // a requirement that purchase already ordered cannot vanish silently (Admin may)
      const P = po_(),
        busy = rows.filter((r) => {
          const o = P.get(r);
          return o && o.has && o.jc;
        });
      if (busy.length)
        throw new Error(
          "Purchase has already ordered " +
            busy
              .map((r) => P.get(r).reqId)
              .slice(0, 5)
              .join(", ") +
            " (JC PO# entered). Ask purchase to cancel it instead.",
        );
    }
    if (!rows.length)
      throw new Error("That row no longer exists - reload the screen.");
    if (Object.keys(fps).length) {
      // all selected rows read in one go
      const lo = Math.min.apply(null, rows),
        hi = Math.max.apply(null, rows),
        w = hdrs_(sh).length,
        rg = sh.getRange(lo, 1, hi - lo + 1, w),
        R = rg.getValues(),
        Dv = rg.getDisplayValues();
      rows.forEach((r) =>
        sameRow_(key, r, fps[r], { raw: R[r - lo], disp: Dv[r - lo] }),
      );
    }
    if (key === "bills" && !adm && typeof billIdx_ === "function") {
      // a bill with payments stays on record; Admin may remove it
      const X = billIdx_();
      rows.forEach((r) => {
        const b = X.list.find((x) => x.row === r);
        if (b && b.pays.length)
          throw new Error(
            b.id +
              " has payments recorded - remove the payments first, or ask the Admin.",
          );
      });
    }
    if (key === "sites" && typeof siteIdx_ === "function") {
      // a site with snags / visits / expenses keeps its history: delete those first
      const X = siteIdx_();
      rows.forEach((r) => {
        const st = Object.keys(X.site)
          .map((k) => X.site[k])
          .find((x) => x.row === r);
        if (st && (st.snags.length || st.visits.length || st.exps.length))
          throw new Error(
            st.id +
              " has " +
              st.snags.length +
              " snags, " +
              st.visits.length +
              " visits and " +
              st.exps.length +
              " expenses - its history cannot be deleted. Set its stage to Closed instead.",
          );
      });
    }
    if (key === "mreqs" && !adm) {
      // a requisition line already issued stays on record (its Issues rows exist); Admin may remove it
      const hd = hdrs_(sh).map((x) => String(x).toLowerCase()),
        qi = hd.indexOf("issued qty"),
        mi = hd.indexOf("mr no");
      rows.forEach((r) => {
        const v = sh.getRange(r, 1, 1, hd.length).getValues()[0];
        if (qi >= 0 && Number(v[qi]) > 0)
          throw new Error(
            String(v[mi]) +
              ": a line that has already been issued cannot be deleted - its issue is in Issues. Ask the Admin.",
          );
      });
    }
    if (key === "prod") {
      const me = String(s.u).toLowerCase(),
        si = headerIndex_(sh, "WO Status"),
        ci = headerIndex_(sh, "Created by"),
        ii = headerIndex_(sh, PROD_CFG.issuedQty),
        wi = headerIndex_(sh, INV_CFG.woHeader);
      const lo = Math.min.apply(null, rows),
        blk = sh
          .getRange(
            lo,
            1,
            Math.max.apply(null, rows) - lo + 1,
            hdrs_(sh).length,
          )
          .getValues();
      rows.forEach((r) => {
        const g = (c) => (c ? blk[r - lo][c - 1] : "");
        if (!adm && ii && Number(g(ii)) > 0)
          throw new Error(
            "WO " +
              g(wi) +
              ": a line that has already been issued cannot be deleted. Reverse the issue with an Adjustment first.",
          );
        if (
          si &&
          /^draft$/i.test(String(g(si))) &&
          String(g(ci)).toLowerCase() !== me &&
          s.m.indexOf("Admin") < 0
        )
          throw new Error("That draft belongs to someone else.");
      });
    }
    const n = dropRows_(sh, rows),
      pair =
        key === "requirements" ? "pos" : key === "pos" ? "requirements" : "";
    if (pair)
      dropRows_(SpreadsheetApp.getActive().getSheetByName(SH[pair].s), rows); // Requirements and Purchase Orders stay lined up row for row
    bust_(pair ? ["requirements", "pos", "stock"] : [key, "stock"]);
    return { deleted: n };
  });
}
/** Admin only: empties every data row of one table (typed cells only - formulas and headers stay). */
function api_deleteAll_x_(t, key, confirm) {
  const d = access_(t, key),
    s = ses_(t);
  if (s.m.indexOf("Admin") < 0 || !canDel_(s, key))
    throw new Error("Only an Admin can delete a whole table.");
  if (String(confirm).trim().toUpperCase() !== "DELETE")
    throw new Error("Type DELETE to confirm.");
  return locked_(function () {
    const sh = SpreadsheetApp.getActive().getSheetByName(d.s),
      f = INV_CFG.firstDataRow,
      n = sh.getMaxRows() - f + 1;
    if (n < 1) return { deleted: 0 };
    const out = clearRows_(sh, f, n);
    if (key === "requirements") {
      const P = SpreadsheetApp.getActive().getSheetByName(SH.pos.s),
        pn = P.getMaxRows() - f + 1;
      if (pn > 0) clearRows_(P, f, pn);
    }
    bust_(
      key === "requirements" || key === "pos"
        ? ["requirements", "pos", "stock"]
        : [key, "stock"],
    );
    return { deleted: out };
  });
}

function api_prodAction_x_(t, row, action, extra) {
  access_(t, "prod");
  if (!canAct_(ses_(t), "prod"))
    throw new Error("You do not have permission to use BOM actions.");
  {
    const sh = SpreadsheetApp.getActive().getSheetByName(
        INV_CFG.productionSheet,
      ),
      c = headerIndex_(sh, INV_CFG.woHeader);
    if (c && Number(row) >= INV_CFG.firstDataRow) {
      const w = sh.getRange(Number(row), c).getDisplayValue();
      if (woHeld_()[mk_(w)])
        throw new Error(
          "Accounts have not given the WO No for " +
            w +
            " yet - it reaches Inventory after that.",
        );
    }
  }
  action = String(action);
  extra = extra || {};
  if (/^Issue/.test(action) && issViaMr_()) throw new Error(ISS_MR_MSG);
  const ex = {};
  if (/^Issue/.test(action)) {
    // required on every issue made from the web app
    ex.challan = txt_(extra.challan, 60);
    ex.issuedTo = txt_(extra.issuedTo, 100);
    if (!ex.challan) throw new Error("Issue Slip / Challan # is required.");
    if (!ex.issuedTo) throw new Error("Issued to is required.");
  }
  if (action === "Raise Requirement") {
    ex.reqBy = date_(extra.reqBy);
    if (!ex.reqBy) throw new Error("Required by date is required.");
    if (ex.reqBy.getTime() < today_().getTime())
      throw new Error("Required by date cannot be in the past.");
  }
  row = Number(row);
  const s0 = ses_(t);
  const res = locked_(function () {
    const sh = SpreadsheetApp.getActive().getSheetByName(
        INV_CFG.productionSheet,
      ),
      hd = hdrs_(sh);
    if (!(row >= INV_CFG.firstDataRow) || row > sh.getMaxRows())
      throw new Error(
        "CHANGED: That row no longer exists - the screen has been reloaded. Please try again.",
      );
    const rg = sh.getRange(row, 1, 1, hd.length),
      raw = rg.getValues()[0],
      disp = rg.getDisplayValues()[0]; // the line, read once
    sameRow_("prod", row, extra.fp, { raw: raw, disp: disp });
    const sc = hd.indexOf("WO Status");
    if (sc >= 0 && /^draft$/i.test(String(raw[sc])))
      throw new Error(
        "Publish this WO first - actions are only available on published WOs.",
      );
    ACTING_USER_ = String(s0.u); // Issues made from BOM are signed with the login
    ACTION_EXTRA_ = ex;
    const lh = hd.map((x) => String(x).toLowerCase()),
      wI = lh.indexOf(String(INV_CFG.woHeader).toLowerCase()),
      mI = lh.indexOf("material id"),
      qI = lh.indexOf("issued qty");
    const woL = wI >= 0 ? String(disp[wI]).trim() : "",
      matL = mI >= 0 ? String(raw[mI] || "").trim() : "";
    let out;
    ISS_WO_ = woL; // stock reserved for this WO counts as available for its own BOM line
    try {
      out = runProductionAction_(sh, row, action, { hd: hd, v: raw });
    } finally {
      ISS_WO_ = "";
    }
    if ((out.wrote || []).indexOf("issues") >= 0 && out.set && qI >= 0) {
      const now = nv_(out.set["Issued Qty"]) - (Number(raw[qI]) || 0);
      if (
        now > 0 &&
        allocUse_([{ wo: woL, mat: matL, q: now }], "BOM row " + row)
      )
        out.wrote = out.wrote.concat(["allocations"]);
    }
    bust_(["prod"].concat(out.wrote || []));
    return { out: out, raw: raw, disp: disp, hd: hd };
  });
  return prodLine_(s0, row, res); // the browser swaps this one line in - no full reload
}
/** Raise requirements for many BOM lines at once (any WOs). One Requirements row per BOM line - so each keeps its own WO#
 *  (e.g. 3421 laminate 4 and 3456 laminate 6) - and they carry a shared "Raised together" note so Purchase sees them as one request.
 *  lines = [{row, fp, qty}]; qty blank = the shortage (still to issue minus what is in stock, shared fairly across the lines). */
/** A WO# that Inventory may issue against: on a published BOM line or in Work Orders. */
function woKnown_(wo) {
  wo = mk_(wo);
  if (!wo) return false;
  if (!MEMO_.woKnown) {
    const set = {};
    try {
      const P = list_("prod"),
        i = P.h.indexOf(INV_CFG.woHeader) + 1;
      if (i)
        P.d.forEach((r) => {
          const k = mk_(r[i]);
          if (k) set[k] = 1;
        });
    } catch (e) {}
    try {
      const W = raw_("wos"),
        i = W.h.indexOf("WO No") + 1;
      if (i)
        W.d.forEach((r) => {
          const k = mk_(r[i]);
          if (k) set[k] = 1;
        });
    } catch (e) {}
    MEMO_.woKnown = set;
  }
  return !!MEMO_.woKnown[wo];
}
/** Admin switch for issues (Script property ISS_WO): 'any' = any WO# (old WOs made before this ERP), 'known' = only WOs in BOM / Work Orders. */
const ISS_RULES = {
  any: "Any WO# - old work orders allowed",
  known: "Only WOs in the system (BOM or Work Orders)",
};
function issRule_() {
  let r = "";
  try {
    r = PropertiesService.getScriptProperties().getProperty("ISS_WO") || "";
  } catch (e) {}
  return ISS_RULES[r] ? r : "any";
}
function api_issRule(t, rule) {
  const s = ses_(t);
  if (rule != null) {
    if (s.m.indexOf("Admin") < 0)
      throw new Error("Only an Admin can change this.");
    if (!ISS_RULES[rule]) throw new Error("Unknown rule.");
    PropertiesService.getScriptProperties().setProperty("ISS_WO", rule);
  } else access_(t, "issues");
  return { rule: issRule_(), rules: ISS_RULES };
}
function issueWoCheck_(wo, tag) {
  wo = String(wo == null ? "" : wo).trim();
  if (!wo) throw new Error((tag || "") + "WO# is required for every issue.");
  if (!/^[A-Za-z0-9][A-Za-z0-9 \/._-]{0,39}$/.test(wo))
    throw new Error(
      (tag || "") + 'WO# "' + wo + '" does not look like a work order number.',
    );
  if (issRule_() === "any" && !woKnown_(wo)) return; // an old WO made before the ERP - allowed by the Admin rule
  if (!woKnown_(wo))
    throw new Error(
      (tag || "") +
        "WO# " +
        wo +
        " is not a known work order (not in BOM or Work Orders). Check the number, or ask the Admin to allow old WOs (Issues > WO# rule).",
    );
  if (woHeld_()[mk_(wo)])
    throw new Error(
      (tag || "") + "accounts have not given the WO No for " + wo + " yet.",
    );
}
function api_prodReqMany_x_(t, lines, reqBy) {
  access_(t, "prod");
  const s0 = ses_(t);
  if (!canAct_(s0, "prod"))
    throw new Error("You do not have permission to use BOM actions.");
  lines = Array.isArray(lines) ? lines.slice(0, 300) : [];
  if (!lines.length) throw new Error("Tick at least one BOM line.");
  const rb = date_(reqBy);
  if (!rb) throw new Error("Required by date is required.");
  if (rb.getTime() < today_().getTime())
    throw new Error("Required by date cannot be in the past.");
  const held = woHeld_();
  return locked_(function () {
    const sh = SpreadsheetApp.getActive().getSheetByName(
        INV_CFG.productionSheet,
      ),
      hd = hdrs_(sh),
      lc = hd.map((x) => String(x).toLowerCase()),
      C = (n) => lc.indexOf(String(n).toLowerCase());
    const rows = lines.map((l) => Number(l.row));
    if (rows.some((r) => !(r >= INV_CFG.firstDataRow) || r > sh.getMaxRows()))
      throw new Error(
        "CHANGED: a ticked line no longer exists - the screen has been reloaded. Please try again.",
      );
    const lo = Math.min.apply(null, rows),
      hi = Math.max.apply(null, rows),
      rg = sh.getRange(lo, 1, hi - lo + 1, hd.length),
      RAW = rg.getValues(),
      DISP = rg.getDisplayValues();
    const iM = C("Material ID"),
      iQ = C("Order Qty"),
      iI = C("Issued Qty"),
      iS = C("Action Status"),
      iW = C(INV_CFG.woHeader),
      iWS = C("WO Status");
    if (iM < 0 || iQ < 0 || iS < 0)
      throw new Error(
        "Production Information needs Material ID, Order Qty and Action Status columns.",
      );
    const left = {},
      todo = [];
    lines.forEach((l, k) => {
      const row = rows[k],
        raw = RAW[row - lo],
        disp = DISP[row - lo],
        tag = "Line " + (k + 1) + " (row " + row + "): ";
      sameRow_("prod", row, l.fp, { raw: raw, disp: disp });
      const wo = String(iW >= 0 ? disp[iW] : "").trim(),
        mat = String(raw[iM] || "").trim(),
        st = String(raw[iS] || "");
      if (iWS >= 0 && /^draft$/i.test(String(raw[iWS])))
        throw new Error(tag + "publish WO " + wo + " first.");
      if (wo && held[mk_(wo)])
        throw new Error(
          tag + "accounts have not given the WO No for " + wo + " yet.",
        );
      if (/^Requirement raised/.test(st))
        throw new Error(
          tag +
            mat +
            " for WO " +
            wo +
            " is already done: " +
            st.split("|")[0].trim(),
        );
      if (!mat) throw new Error(tag + "no Material ID.");
      const pend =
        (Number(raw[iQ]) || 0) - (iI >= 0 ? Number(raw[iI]) || 0 : 0);
      if (!(pend > 0))
        throw new Error(
          tag + mat + " for WO " + wo + " has nothing left to issue.",
        );
      if (!(mat in left)) {
        const a = getAvailableQty_(mat);
        if (a === null) throw new Error(tag + mat + " is not in Materials.");
        left[mat] = Math.max(0, a);
      }
      const shortBy = Math.max(0, pend - left[mat]);
      left[mat] = Math.max(0, left[mat] - pend);
      const q = blank_(l.qty) ? shortBy : num_(l.qty, tag + "Qty");
      if (!(q > 0))
        throw new Error(
          tag +
            "stock covers " +
            mat +
            " for WO " +
            wo +
            " - use Issue, or untick it.",
        );
      if (q > pend)
        throw new Error(
          tag + "cannot request more than is still to issue (" + pend + ").",
        );
      todo.push({ row: row, wo: wo, mat: mat, q: q });
    });
    const req = SpreadsheetApp.getActive().getSheetByName(
      INV_CFG.requirementsSheet,
    );
    if (!req) throw new Error("Missing sheet: " + INV_CFG.requirementsSheet);
    const rh = hdrs_(req).map((x) => String(x).toLowerCase()),
      ids = nextIds_("requirements", todo.length),
      r0 = nextEmptyRow_(req, "Req Dt"),
      today = bizDay_(0),
      dt = fmtDate_(today),
      me = String(s0.u);
    if (r0 + todo.length - 1 > req.getMaxRows())
      req.insertRowsAfter(req.getMaxRows(), todo.length + 100);
    const grp =
      todo.length > 1
        ? " | Raised together: " +
          todo
            .map((x) => x.wo + " " + x.mat + " " + x.q)
            .join(", ")
            .slice(0, 300)
        : "";
    const put = (name, vals) => {
      const c = rh.indexOf(name.toLowerCase());
      if (c >= 0)
        req.getRange(r0, c + 1, vals.length, 1).setValues(vals.map((v) => [v]));
    }; // one call per column, not per row
    put("Req ID", ids);
    put(
      "Req Dt",
      todo.map(() => today),
    );
    put(
      "Material ID",
      todo.map((x) => x.mat),
    );
    put(
      "Required Qty",
      todo.map((x) => x.q),
    );
    put(
      "Reason",
      todo.map(() => "WO requirement"),
    );
    put(
      "WO#",
      todo.map((x) => x.wo),
    );
    put(
      "Required by(Date)",
      todo.map(() => rb),
    );
    put(
      "Requested by",
      todo.map(() => me),
    );
    put(
      "Remarks",
      todo.map((x) => "Production Information row " + x.row + grp),
    );
    poStamp_(
      todo.map((x, k) => ({ row: r0 + k, id: ids[k], dt: today, mat: x.mat })),
    );
    todo.forEach((x, k) =>
      sh
        .getRange(x.row, iS + 1)
        .setValue(
          "Requirement raised " + ids[k] + " | " + dt + " | Qty " + x.q,
        ),
    );
    bust_(["prod", "requirements", "pos"]);
    return {
      n: todo.length,
      ids: ids,
      lines: todo.map((x, k) => ({ id: ids[k], wo: x.wo, mat: x.mat, q: x.q })),
    };
  });
}
/** Stock of every material for the material picker: { id: [On-hand, Allocated, Available, On order] }. Uses the cached Stock list. */
function api_avail(t) {
  const s = ses_(t),
    keys = [
      "stock",
      "issues",
      "receipts",
      "allocations",
      "adjustments",
      "opening",
      "requirements",
      "pos",
      "prod",
    ];
  if (!keys.some((k) => can_(s, k)))
    throw new Error("You do not have access to stock.");
  const S = list_("stock"),
    i = (n) => S.h.indexOf(n) + 1,
    iM = i("Material ID"),
    iO = i("On-hand"),
    iA = i("Allocated (open)"),
    iV = i("Available"),
    iR = i("On order"),
    out = {};
  S.d.forEach((r) => {
    const id = String(r[iM] || "").trim();
    if (id) out[id] = [nv_(r[iO]), nv_(r[iA]), nv_(r[iV]), nv_(r[iR])];
  });
  return { at: Date.now(), m: out };
}
function api_prodReqMany(t, lines, reqBy, rid) {
  return timed_(rid, () => api_prodReqMany_x_(t, lines, reqBy));
}
/** The updated BOM line, built from the line already read + what the action changed (no sheet re-read). */
function prodLine_(s, row, res) {
  const hd = res.hd,
    cells = res.disp.map((x, j) =>
      res.raw[j] instanceof Date ? fmtDate_(res.raw[j]) : x,
    ),
    set = res.out.set || {};
  Object.keys(set).forEach((k) => {
    const i = hd.indexOf(k);
    if (i >= 0) cells[i] = String(set[k]);
  });
  const T = shape_({ h: hd, d: [[row].concat(cells)] }, "Material ID", (x) =>
    prodFill_(x, res.out.avail),
  );
  return prodView_(s, T).d[0];
}
const r2_ = (n) => Math.round(n * 100) / 100;
/** Prices for the BOM form and the order form (only for people allowed to see them). */
function api_rates(t) {
  const s = ses_(t);
  if (!costOk_(s) && !can_(s, "pos")) return {};
  return list_("rates").r;
}
function writeLines_(sh, o, lines) {
  const hdr = hdrs_(sh).map((x) => x.toLowerCase());
  const col = (n) => hdr.indexOf(n.toLowerCase()) + 1,
    idC = col("Material ID"),
    f = INV_CFG.firstDataRow;
  const kv = sh
    .getRange(f, idC, Math.max(1, sh.getLastRow() - f + 1), 1)
    .getValues();
  let last = -1;
  for (let i = kv.length - 1; i >= 0; i--)
    if (String(kv[i][0]).trim() !== "") {
      last = i;
      break;
    }
  const start = f + last + 1,
    n = lines.length;
  if (start + n - 1 > sh.getMaxRows())
    sh.insertRowsAfter(sh.getMaxRows(), start + n - 1 - sh.getMaxRows());
  const day = today_(),
    woDt = date_(o.woDt),
    cols = {};
  const put = (name, fn) => {
    const c = col(name);
    if (c) cols[c] = fn;
  };
  put("Date", () => day);
  put("WO#", () => txt_(o.wo, 60));
  put("Project No", () => txt_(o.project, 100));
  put("WO Status", () => o.status || "Draft");
  put("Created by", () => o.by || "");
  if (woDt) put("WO Dt", () => woDt);
  if (o.pdd) put("PDD Shutter", () => txt_(o.pdd, 100));
  put("Material ID", (i) => String(lines[i].mat).trim());
  put("Order Qty", (i) => num_(lines[i].qty, "Order Qty"));
  const cs = Object.keys(cols)
      .map(Number)
      .sort((a, b) => a - b),
    done = [];
  try {
    for (let i = 0; i < cs.length; ) {
      let j = i;
      while (j + 1 < cs.length && cs[j + 1] === cs[j] + 1) j++;
      const run = cs.slice(i, j + 1),
        rg = sh.getRange(start, cs[i], n, run.length);
      rg.setValues(lines.map((_, r) => run.map((c) => cols[c](r))));
      done.push(rg.getA1Notation());
      i = j + 1;
    }
  } catch (e) {
    // all-or-nothing: no half-written lines
    if (done.length)
      try {
        sh.getRangeList(done).clearContent();
      } catch (x) {
        /* ignore */
      }
    throw new Error(writeErr_(e));
  }
  return { first: start, n: n };
}

/** Every line of one WO, fresh from the sheet, for the WO-wise editor. */
function api_wo(t, wo) {
  access_(t, "prod");
  needX_(t, "prod", "edit", "edit WOs");
  wo = String(wo || "").trim();
  if (!wo) throw new Error("Enter a WO#.");
  const T = table_(
    INV_CFG.productionSheet,
    "Material ID",
    [
      "WO#",
      "Project No",
      "WO Dt",
      "PDD Shutter",
      "Material ID",
      "Order Qty",
      "Issued Qty",
      "WO Status",
      "Created by",
    ],
    5000,
  );
  const S0 = ses_(t);
  const L = T.d.filter(
    (r) =>
      String(r[1]).trim() === wo &&
      (!/^draft$/i.test(r[8]) || draftMine_(S0, r[9])),
  ); // drafts: the creator and the BOM team
  let iso = "";
  if (L.length) {
    try {
      const sh = SpreadsheetApp.getActive().getSheetByName(
          INV_CFG.productionSheet,
        ),
        c = headerIndex_(sh, "WO Dt"),
        dv = c ? sh.getRange(L[0][0], c).getValue() : "";
      iso =
        dv instanceof Date
          ? Utilities.formatDate(dv, sheetTz_(), "yyyy-MM-dd")
          : "";
    } catch (e) {
      iso = "";
    }
  }
  return {
    wo: wo,
    draft: L.some((r) => /^draft$/i.test(r[8])),
    project: L.length ? L[0][2] : "",
    woDt: iso || (L.length ? L[0][3] : ""),
    pdd: L.length ? L[0][4] : "",
    lines: L.map((r) => ({
      row: r[0],
      mat: r[5],
      qty: Number(r[6]) || 0,
      issued: Number(r[7]) || 0,
    })),
  };
}

/* =====================================================================
 * SPEED LOG - how long every save / edit / delete / screen load takes, per user.
 * The server measures its own part (incl. time waiting behind other people's saves) - users cannot change it.
 * The browser measures what the user really waited (click -> "Saved"); the difference is their network / device.
 * Rows go to the "Speed Log" sheet; Admin > Speed log shows summaries and a CSV download for management.
 * ===================================================================== */
var PERF_LOCK_ = 0;
const PERF_SHEET = "Speed Log";
const PERF_HDR = [
  "When",
  "User",
  "Screen",
  "Action",
  "Total wait (s)",
  "Server (s)",
  "Queue wait (s)",
  "Network & device (s)",
  "Retries",
  "Result",
  "Error",
  "Browser",
  "Connection",
];
function timed_(rid, fn) {
  const t0 = Date.now();
  PERF_LOCK_ = 0;
  REQ_ID_ = rid && /^[A-Za-z0-9]{6,24}$/.test(String(rid)) ? String(rid) : "";
  REQ_N_ = 0;
  try {
    return fn();
  } finally {
    REQ_ID_ = "";
    if (rid && /^[A-Za-z0-9]{6,24}$/.test(String(rid))) {
      try {
        CacheService.getScriptCache().put(
          "pt_" + rid,
          JSON.stringify({ s: Date.now() - t0, l: PERF_LOCK_ }),
          3600,
        );
      } catch (e) {
        /* ignore */
      }
    }
  }
}
function api_add(t, key, o, rid) {
  return timed_(rid, () => withView_(key, o, api_add_x_(t, key, o)));
}
function api_edit(t, key, row, o, rid) {
  return timed_(rid, () => withView_(key, o, api_edit_x_(t, key, row, o)));
}
/** New pages send _v: the save then also returns the refreshed screen (up to 600 rows), saving the browser a second call. */
const VIEW_BACK_MAX = 600;
function withView_(key, o, r) {
  if (!o || !o._v || key === "prod" || !VIEW_[key]) return r;
  let v = null,
    p = null;
  try {
    const l = list_(key),
      rows = ROWS_[key];
    if (l.d.length <= VIEW_BACK_MAX) v = l;
    else if (rows)
      p = { h: l.h, d: l.d.filter((x) => rows[x[0]]), n: l.d.length }; // big screen: only the saved rows go back
  } catch (e) {
    /* the browser reloads instead */
  }
  return { r: r, v: v, p: p };
}
function api_delete(t, key, rows, rid) {
  return timed_(rid, () => api_delete_x_(t, key, rows));
}
function api_deleteAll(t, key, confirm, rid) {
  return timed_(rid, () => api_deleteAll_x_(t, key, confirm));
}
function api_addUser(t, o, rid) {
  return timed_(rid, () => api_addUser_x_(t, o));
}
function api_list(t, key, fresh, rid) {
  return timed_(rid, () => api_list_x_(t, key, fresh));
}
/* ---------- BOM opens light: one small card per WO first; the lines of a WO only when it is clicked ----------
   (the full BOM list is ~5,000 lines - downloading it took ~2 s of the ~3 s it took to open BOM) */
function bomSum_(h, d) {
  const ix = (n) => h.indexOf(n) + 1,
    w = ix("WO#"),
    st = ix("WO Status"),
    a = ix("Action Status"),
    q = ix("Issued Qty"),
    o = ix("Order Qty"),
    pj = ix("Project No"),
    dt = ix("Date"),
    by = ix("Created by"),
    m = {};
  if (!w) return [];
  d.forEach((r) => {
    const k = String(r[w]).trim();
    if (!k) return;
    const dr = st && /^draft$/i.test(String(r[st]).trim());
    const x =
      m[(dr ? "d:" : "p:") + k] ||
      (m[(dr ? "d:" : "p:") + k] = {
        wo: k,
        s: dr ? "d" : "p",
        n: 0,
        left: 0,
        wait: 0,
        project: pj ? String(r[pj] || "") : "",
        dt: dt ? String(r[dt] || "") : "",
        by: by ? String(r[by] || "") : "",
      });
    x.n++;
    const iss = q ? Number(r[q]) || 0 : 0,
      ord = o ? Number(r[o]) || 0 : 0;
    if (iss < ord) x.left++;
    if (a && !String(r[a]).trim() && !(iss > 0)) x.wait++;
    if (!x.project && pj) x.project = String(r[pj] || "");
  });
  return Object.keys(m).map((k) => m[k]);
}
function api_bomSum(t, rid) {
  return timed_(rid, () => {
    access_(t, "prod");
    ensureProd_();
    const r = visibleProd_(t, list_("prod"));
    return { at: Date.now(), l: bomSum_(r.h, r.d) };
  });
}
/** The lines of one WO (same columns as the BOM list) - for a WO clicked before the full list has arrived. */
function api_prodRows(t, wo, rid) {
  return timed_(rid, () => {
    access_(t, "prod");
    ensureProd_();
    wo = String(wo || "").trim();
    const r = visibleProd_(t, list_("prod")),
      w = r.h.indexOf("WO#") + 1;
    return prodView_(ses_(t), {
      h: r.h,
      d: w ? r.d.filter((x) => String(x[w]).trim() === wo) : [],
    });
  });
}
/** Management dashboard for a date range: purchase vs received by month, top vendors, inventory by category, stock health, PO status.
 *  Everything comes from the cached lists - one call per range change. */
function api_mgmt(t, from, to) {
  if (!dashOk_(ses_(t), "mgmt"))
    throw new Error(
      "You do not have access to the Management overview. Ask the admin.",
    );
  const s = ses_(t),
    cP = can_(s, "pos"),
    cR = can_(s, "receipts"),
    cS = can_(s, "stock"),
    cO = can_(s, "openpos");
  if (!cP && !cR && !cS)
    throw new Error("No access to purchase or stock data.");
  const f = date_(from),
    e = date_(to);
  if (!f || !e) throw new Error("Choose a From and To date.");
  if (e < f) throw new Error("To date is before From date.");
  const day = 864e5,
    span = Math.round((e - f) / day) + 1;
  if (span > 1100) throw new Error("Choose a range of 3 years or less.");
  const pf = new Date(f.getTime() - span * day),
    pe = new Date(f.getTime() - day),
    key = (d) =>
      d.getFullYear() * 10000 + (d.getMonth() + 1) * 100 + d.getDate();
  const K0 = key(f),
    K1 = key(e),
    P0 = key(pf),
    P1 = key(pe),
    mk = (d) => d.getFullYear() + "-" + ("0" + (d.getMonth() + 1)).slice(-2);
  const months = [];
  for (
    let d = new Date(f.getFullYear(), f.getMonth(), 1);
    d <= e && months.length < 37;
    d = new Date(d.getFullYear(), d.getMonth() + 1, 1)
  )
    months.push(mk(d));
  const M = {};
  months.forEach((m) => (M[m] = { m: m, pur: 0, rcv: 0 }));
  const out = {
    from: fmtDate_(f),
    to: fmtDate_(e),
    prevFrom: fmtDate_(pf),
    prevTo: fmtDate_(pe),
    months: [],
    k: {},
    prev: {},
  };
  if (cP) {
    const P = list_("pos"),
      i = (n) => P.h.indexOf(n) + 1,
      ven = {},
      jcs = {},
      pj = {};
    let pur = 0,
      prv = 0,
      nr = 0;
    P.d.forEach((r) => {
      if (/cancel/i.test(String(r[i("Purchase action")] || ""))) return;
      const jc = String(r[i("JC PO#")] || "").trim();
      if (!jc) return;
      const d = date_(r[i("JC PO Dt")]);
      if (!d) return;
      const k = key(d),
        amt = Number(r[i("Amount")]) || 0;
      if (!amt) nr++;
      if (k >= K0 && k <= K1) {
        pur += amt;
        jcs[jc] = 1;
        const v = String(r[i("Vendor")] || "-").trim() || "-";
        ven[v] = (ven[v] || 0) + amt;
        if (M[mk(d)]) M[mk(d)].pur += amt;
      } else if (k >= P0 && k <= P1) {
        prv += amt;
        pj[jc] = 1;
      }
    });
    out.k.pur = Math.round(pur);
    out.prev.pur = Math.round(prv);
    out.k.pos = Object.keys(jcs).length;
    out.prev.pos = Object.keys(pj).length;
    out.k.noRate = nr;
    const vs = Object.keys(ven)
      .map((v) => ({ n: v, v: Math.round(ven[v]) }))
      .sort((a, b) => b.v - a.v);
    out.vendors = vs.slice(0, 7);
    if (vs.length > 7)
      out.vendors.push({
        n: "Other (" + (vs.length - 7) + ")",
        v: vs.slice(7).reduce((a, x) => a + x.v, 0),
        other: 1,
      });
  }
  if (cR) {
    const R = list_("receipts"),
      i = (n) => R.h.indexOf(n) + 1;
    let rc = 0,
      prc = 0;
    R.d.forEach((r) => {
      const d = date_(r[i("Receipt Dt")]);
      if (!d) return;
      const k = key(d),
        amt = Number(r[i("Amount")]) || 0;
      if (k >= K0 && k <= K1) {
        rc += amt;
        if (M[mk(d)]) M[mk(d)].rcv += amt;
      } else if (k >= P0 && k <= P1) prc += amt;
    });
    out.k.rcv = Math.round(rc);
    out.prev.rcv = Math.round(prc);
  }
  out.months = months.map((m) => ({
    m: m,
    pur: Math.round(M[m].pur),
    rcv: Math.round(M[m].rcv),
  }));
  if (cS) {
    const S = list_("stock"),
      i = (n) => S.h.indexOf(n) + 1,
      cat = {};
    let inv = 0,
      ok = 0,
      low = 0,
      outS = 0,
      noRate = 0;
    S.d.forEach((r) => {
      const v = Number(r[i("Stock value")]) || 0,
        oh = Number(r[i("On-hand")]) || 0,
        av = Number(r[i("Available")]) || 0,
        msl = Number(r[i("MSL")]) || 0;
      inv += v;
      const c =
        String(r[i("Category")] || "Uncategorised").trim() || "Uncategorised";
      if (v) cat[c] = (cat[c] || 0) + v;
      if (oh > 0 && r[i("Rate")] === "") noRate++;
      if (oh <= 0) outS++;
      else if (msl > 0 && av < msl) low++;
      else ok++;
    });
    out.k.inv = Math.round(inv);
    out.k.invNoRate = noRate;
    const cs = Object.keys(cat)
      .map((c) => ({ n: c, v: Math.round(cat[c]) }))
      .sort((a, b) => b.v - a.v);
    out.cats = cs.slice(0, 7);
    if (cs.length > 7)
      out.cats.push({
        n: "Other (" + (cs.length - 7) + ")",
        v: cs.slice(7).reduce((a, x) => a + x.v, 0),
        other: 1,
      });
    out.health = { ok: ok, low: low, out: outS };
  }
  if (cO) {
    const O = list_("openpos"),
      i = (n) => O.h.indexOf(n) + 1,
      st = { Open: 0, Overdue: 0, Closed: 0 };
    O.d.forEach((r) => {
      const p = String(r[i("Position")] || "");
      if (p in st) st[p]++;
    });
    out.poStatus = st;
  }
  return out;
}
function api_dash(t, rid) {
  return timed_(rid, () => api_dash_x_(t));
}

function perfSheet_() {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName(PERF_SHEET);
  if (!sh) {
    sh = ss.insertSheet(PERF_SHEET);
    sh.getRange(1, 1, 1, PERF_HDR.length)
      .setValues([PERF_HDR])
      .setFontWeight("bold")
      .setBackground("#59280a")
      .setFontColor("#ffffff");
    sh.setFrozenRows(1);
    sh.getRange("A:A").setNumberFormat("dd-MMM-yyyy HH:mm:ss");
    sh.getRange("E:H").setNumberFormat("0.00");
    try {
      sh.setTabColor("#c8863a");
    } catch (e) {
      /* ignore */
    }
  }
  return sh;
}
/** Browser sends its measurements in small batches. The user name comes from the login, never from the browser. */
function api_perf(t, rows) {
  const s = ses_(t);
  rows = (Array.isArray(rows) ? rows : []).slice(0, 200);
  if (!rows.length) return { ok: true, n: 0 };
  const c = CacheService.getScriptCache(),
    rids = rows
      .map((r) => "pt_" + String(r.rid || ""))
      .filter((k) => /^pt_[A-Za-z0-9]{6,24}$/.test(k)),
    srv = rids.length ? c.getAll(rids) : {};
  const clamp = (x, hi) => {
    x = Number(x);
    return isFinite(x) ? Math.min(Math.max(x, 0), hi) : 0;
  };
  const out = rows.map((r) => {
    const sv = srv["pt_" + r.rid] ? JSON.parse(srv["pt_" + r.rid]) : null,
      tot = clamp(r.ms, 3.6e6) / 1000;
    const server = sv ? sv.s / 1000 : "",
      queue = sv ? sv.l / 1000 : "";
    let when = new Date(clamp(r.at, 9e15));
    if (isNaN(when.getTime()) || Math.abs(when - new Date()) > 864e5 * 3)
      when = new Date();
    return [
      when,
      String(s.u),
      txt_(r.s, 40) || "",
      txt_(r.a, 60) || "",
      Math.round(tot * 100) / 100,
      server === "" ? "" : Math.round(server * 100) / 100,
      queue === "" ? "" : Math.round(queue * 100) / 100,
      server === "" ? "" : Math.round(Math.max(0, tot - server) * 100) / 100,
      clamp(r.n, 20),
      r.ok ? "OK" : "Failed",
      txt_(r.e, 200) || "",
      txt_(r.b, 60) || "",
      txt_(r.c, 40) || "",
    ];
  });
  const lock = LockService.getDocumentLock(); // separate from the save lock - logging never slows saving down
  if (!lock.tryLock(8000)) return { ok: false };
  try {
    const sh = perfSheet_(),
      last = sh.getLastRow();
    sh.getRange(last + 1, 1, out.length, PERF_HDR.length).setValues(out);
    if (last > 60000) sh.deleteRows(2, 10000); // keep the log to a manageable size (oldest rows go first)
  } finally {
    lock.releaseLock();
  }
  return { ok: true, n: out.length };
}
/** Admin report: per-user and per-action summaries for a date range (+ the matching rows for CSV). */
function api_perfReport(t, from, to, user) {
  admin_(t);
  const sh = SpreadsheetApp.getActive().getSheetByName(PERF_SHEET);
  const empty = {
    users: [],
    actions: [],
    rows: [],
    total: 0,
    from: from,
    to: to,
    names: [],
  };
  if (!sh || sh.getLastRow() < 2) return empty;
  const f = from ? sheetDate_(from) : bizDay_(-6),
    tt = to ? sheetDate_(to) : bizDay_(0),
    end = new Date(tt.getTime() + 864e5);
  const data = sh
    .getRange(2, 1, sh.getLastRow() - 1, PERF_HDR.length)
    .getValues();
  const names = Array.from(new Set(data.map((r) => String(r[1]))))
    .filter(Boolean)
    .sort();
  const rows = data.filter(
    (r) =>
      r[0] instanceof Date &&
      r[0] >= f &&
      r[0] < end &&
      (!user || String(r[1]) === user),
  );
  const stat = (list) => {
    const tot = list.map((r) => Number(r[4]) || 0).sort((a, b) => a - b),
      sv = list.filter((r) => r[5] !== ""),
      n = list.length;
    const avg = (a) =>
        a.length
          ? Math.round((a.reduce((x, y) => x + y, 0) / a.length) * 100) / 100
          : 0,
      pct = (q) =>
        tot.length
          ? tot[Math.min(tot.length - 1, Math.floor(q * (tot.length - 1)))]
          : 0;
    return {
      n: n,
      avg: avg(tot),
      med: pct(0.5),
      p90: pct(0.9),
      max: tot.length ? tot[tot.length - 1] : 0,
      server: avg(sv.map((r) => Number(r[5]) || 0)),
      queue: avg(sv.map((r) => Number(r[6]) || 0)),
      net: avg(sv.map((r) => Number(r[7]) || 0)),
      fail: list.filter((r) => r[9] !== "OK").length,
      retries: list.reduce((x, r) => x + (Number(r[8]) || 0), 0),
      slow: tot.filter((x) => x > 5).length,
    };
  };
  const group = (idx) => {
    const m = {};
    rows.forEach((r) => {
      const k = String(r[idx]);
      (m[k] = m[k] || []).push(r);
    });
    return Object.keys(m)
      .map((k) => Object.assign({ key: k }, stat(m[k])))
      .sort((a, b) => b.avg - a.avg);
  };
  const fmt = (d) =>
    Utilities.formatDate(d, sheetTz_(), "dd-MMM-yyyy HH:mm:ss");
  const recent = rows
    .slice(-5000)
    .reverse()
    .map((r) => [fmt(r[0])].concat(r.slice(1)));
  return {
    from: Utilities.formatDate(f, sheetTz_(), "yyyy-MM-dd"),
    to: Utilities.formatDate(tt, sheetTz_(), "yyyy-MM-dd"),
    names: names,
    total: rows.length,
    all: stat(rows),
    users: group(1),
    actions: group(3),
    rows: recent,
    hdr: PERF_HDR,
  };
}
