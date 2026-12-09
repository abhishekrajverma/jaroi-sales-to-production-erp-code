/* WhatsApp.gs - WhatsApp Cloud API messages.
   Same Apps Script project as Code.gs: all files share one global scope.
   Nothing here runs at load time, so file order does not matter. */
/* =====================================================================
 * WHATSAPP SETUP (WhatsApp Cloud API by Meta) - the keys live in Script properties, never in the code:
 *   Apps Script editor > Project Settings (gear) > Script properties > Add:
 *     WA_TOKEN     permanent access token (System User token with whatsapp_business_messaging)
 *     WA_PHONE_ID  the "Phone number ID" from WhatsApp Manager / API Setup (not the phone number itself)
 *     WA_TEMPLATE  optional, default: purchase_order   (approved template with a DOCUMENT header)
 *     WA_LANG      optional, default: en
 *   Template body must have 4 variables: {{1}} vendor name, {{2}} JC PO#, {{3}} number of items, {{4}} delivery date.
 *   Then run testWhatsApp() once from the editor (it sends a test PO PDF to WA_TEST_TO, your own number).
 * ===================================================================== */
const WA_API = "https://graph.facebook.com/v23.0/";
function waCfg_() {
  const p = PropertiesService.getScriptProperties(),
    tok = p.getProperty("WA_TOKEN"),
    id = p.getProperty("WA_PHONE_ID");
  if (!tok || !id) return null;
  return {
    tok: tok.trim(),
    id: id.trim(),
    tpl: (p.getProperty("WA_TEMPLATE") || "purchase_order").trim(),
    lang: (p.getProperty("WA_LANG") || "en").trim(),
  };
}
/** Indian 10-digit numbers get 91 in front; anything else is used as typed (digits only). */
function waNum_(ph) {
  let d = String(ph || "").replace(/\D/g, "");
  if (d.length === 11 && d[0] === "0") d = d.slice(1);
  if (d.length === 10) d = "91" + d;
  return d.length >= 11 && d.length <= 15 ? d : "";
}
function waCall_(W, path, opt) {
  const r = UrlFetchApp.fetch(
    WA_API + path,
    Object.assign(
      {
        method: "post",
        muteHttpExceptions: true,
        headers: { Authorization: "Bearer " + W.tok },
      },
      opt,
    ),
  );
  let j = {};
  try {
    j = JSON.parse(r.getContentText() || "{}");
  } catch (e) {
    /* not JSON */
  }
  if (r.getResponseCode() >= 300 || j.error) {
    const e = j.error || {};
    throw new Error(
      "WhatsApp: " +
        (e.error_user_msg || e.message || "HTTP " + r.getResponseCode()) +
        (e.code ? " (code " + e.code + ")" : ""),
    );
  }
  return j;
}
/** Uploads the PDF to WhatsApp, then sends the approved template with the PDF as its header. */
function waSendPdf_(W, to, blob, vars) {
  const up = waCall_(W, W.id + "/media", {
    payload: {
      messaging_product: "whatsapp",
      type: "application/pdf",
      file: blob,
    },
  });
  const msg = waCall_(W, W.id + "/messages", {
    contentType: "application/json",
    payload: JSON.stringify({
      messaging_product: "whatsapp",
      recipient_type: "individual",
      to: to,
      type: "template",
      template: {
        name: W.tpl,
        language: { code: W.lang },
        components: [
          {
            type: "header",
            parameters: [
              {
                type: "document",
                document: { id: up.id, filename: blob.getName() },
              },
            ],
          },
          {
            type: "body",
            parameters: vars.map((x) => ({
              type: "text",
              text: String(x == null || x === "" ? "-" : x).slice(0, 200),
            })),
          },
        ],
      },
    }),
  });
  return {
    sent: true,
    id: (msg.messages && msg.messages[0] && msg.messages[0].id) || "",
  };
}
/** Run once from the script editor after adding the keys: sends a small test PDF to WA_TEST_TO (your number). */
function testWhatsApp() {
  ownerOnlyTools_();
  const W = waCfg_();
  if (!W)
    throw new Error(
      "Add WA_TOKEN and WA_PHONE_ID in Project Settings > Script properties first.",
    );
  const to = waNum_(
    PropertiesService.getScriptProperties().getProperty("WA_TEST_TO"),
  );
  if (!to)
    throw new Error(
      "Add WA_TEST_TO (your own WhatsApp number) in Script properties.",
    );
  const pdf = Utilities.newBlob(
    "<h2>Jaroi - WhatsApp test</h2><p>If you can read this, PO PDFs will reach vendors.</p>",
    "text/html",
  )
    .getAs("application/pdf")
    .setName("Jaroi_WhatsApp_test.pdf");
  const r = waSendPdf_(W, to, pdf, ["Test", "TEST-001", "1", "today"]);
  Logger.log("Sent. Message id: " + r.id);
  return "Sent to " + to + " - check your WhatsApp.";
}
function api_waReady(t) {
  access_(t, "pos");
  return !!waCfg_();
}
