/* Links.gs - App switcher: links to the company's other web apps (Production ERP, Task Manager ...), shown in a
   dropdown at the top of the sidebar. Admin adds / edits / removes them. Stored in Script Properties (no sheet).
   Same Apps Script project as Code.gs: all files share one global scope. Nothing here runs at load time. */
const LINKS_KEY = "APP_LINKS",
  LINKS_MAX = 12;
const LINK_ICONS = [
  "box",
  "factory",
  "tasks",
  "chart",
  "wallet",
  "users",
  "cart",
  "doc",
  "globe",
  "pen",
];
function links_() {
  let a = [];
  try {
    a = JSON.parse(
      PropertiesService.getScriptProperties().getProperty(LINKS_KEY) || "[]",
    );
  } catch (e) {
    a = [];
  }
  return Array.isArray(a) ? a : [];
}
/** Sent with the login data (boot_), so the dropdown opens instantly - no extra server call. */
function linksFor_(s) {
  return { list: links_(), admin: !!(s && s.m && s.m.indexOf("Admin") >= 0) };
}
function api_links(t) {
  return linksFor_(ses_(t));
}
/** Admin saves the whole list (add / edit / delete / reorder in one go). */
function api_linksSave(t, list) {
  const s = ses_(t);
  if (s.m.indexOf("Admin") < 0)
    throw new Error("Only an Admin can change the app links.");
  if (!Array.isArray(list)) throw new Error("Nothing to save.");
  if (list.length > LINKS_MAX)
    throw new Error("Up to " + LINKS_MAX + " apps can be linked.");
  const seen = {};
  const out = list.map((x, i) => {
    const name = String((x && x.name) || "")
        .replace(/\s+/g, " ")
        .trim()
        .slice(0, 40),
      sub = String((x && x.sub) || "")
        .replace(/\s+/g, " ")
        .trim()
        .slice(0, 50);
    const url = String((x && x.url) || "").trim();
    if (!name) throw new Error("App " + (i + 1) + ": enter a name.");
    if (!/^https:\/\/[^\s"'<>]+$/i.test(url) || url.length > 500)
      throw new Error(
        name +
          ": the link must be a full https:// address (copy it from the browser).",
      );
    if (seen[name.toLowerCase()])
      throw new Error(name + " is in the list twice.");
    seen[name.toLowerCase()] = 1;
    return {
      id: String(x.id || "L" + Date.now().toString(36) + i).slice(0, 20),
      name: name,
      sub: sub,
      url: url,
      icon: LINK_ICONS.indexOf(x.icon) >= 0 ? x.icon : "globe",
    };
  });
  return locked_(() => {
    PropertiesService.getScriptProperties().setProperty(
      LINKS_KEY,
      JSON.stringify(out),
    );
    return linksFor_(s);
  });
}
