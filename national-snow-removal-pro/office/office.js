/* National Snow Removal · report review (office). Reports wait here; the office opens the PDF, checks it,
   types or confirms the client's email and sends. Nothing is sent to a client from anywhere else. */
import * as pdfjs from "./vendor/pdf.min.js?v=4.10.38";
pdfjs.GlobalWorkerOptions.workerSrc = new URL("./vendor/pdf.worker.min.js?v=4.10.38", import.meta.url).href;

const C = window.OFFICE, API = C.api, TZ = "America/Toronto";
/* Guard (NK 12-20 bug): DOM append/replaceChildren print a null child as the text "null". Drop null/false children everywhere. */
for (const m of ["append", "prepend", "replaceChildren"]) { const o = Element.prototype[m]; Element.prototype[m] = function (...k) { return o.apply(this, k.filter((x) => x != null && x !== false)); }; }
const EMAIL_RE = /^[^\s@,;<>]+@[^\s@,;<>]+\.[a-z]{2,}$/i;
const app = document.getElementById("app");
const S = { token: sessionStorage.getItem("office-token") || "", name: sessionStorage.getItem("office-name") || "", reports: [], loaded: false, loadedAt: 0, replyTo: "", keepDays: 0,
  tab: sessionStorage.getItem("office-tab") || "awaiting", q: "", client: "", from: "", to: "", sel: new Set(), log: null, notice: "", head: "", back: "#/",
  arc: { q: "", status: "", client: "", period: "", from: "", to: "", page: 1 } };

/* ---------- small helpers ---------- */
function h(tag, props, ...kids) {
  const el = document.createElement(tag);
  for (const [k, v] of Object.entries(props || {})) {
    if (v == null || v === false) continue;
    if (k === "class") el.className = v;
    else if (k.startsWith("on")) el.addEventListener(k.slice(2), v);
    else if (k === "value") el.value = v;
    else if (k === "checked" || k === "disabled" || k === "hidden") el[k] = !!v;
    else el.setAttribute(k, v === true ? "" : v);
  }
  for (const c of kids.flat(9)) if (c != null && c !== false) el.append(c.nodeType ? c : document.createTextNode(String(c)));
  return el;
}
function tick() {
  const NS = "http://www.w3.org/2000/svg", s = document.createElementNS(NS, "svg"), p = document.createElementNS(NS, "polyline");
  s.setAttribute("viewBox", "0 0 12 12"); s.setAttribute("aria-hidden", "true");
  p.setAttribute("points", "2.1,6.7 4.9,9.3 10.3,2.7"); p.setAttribute("fill", "none"); p.setAttribute("stroke", "currentColor"); p.setAttribute("stroke-width", "1.1"); p.setAttribute("stroke-linecap", "round"); p.setAttribute("stroke-linejoin", "round");
  s.append(p); return s;
}
const tx = (v) => (v == null ? "" : String(v)); // never print null/undefined from a missing field
const plural = (n, one, many) => `${n} ${n === 1 ? one : many || one + "s"}`;
const fmt12 = (t) => { if (!/^\d\d:\d\d$/.test(t || "")) return t || ""; let [hh, mm] = t.split(":").map(Number); const ap = hh < 12 ? "AM" : "PM"; hh = hh % 12 || 12; return `${hh}:${String(mm).padStart(2, "0")} ${ap}`; };
const fmtDay = (d) => { if (!/^\d{4}-\d\d-\d\d$/.test(d || "")) return d || ""; const [y, m, dd] = d.split("-").map(Number); return new Intl.DateTimeFormat("en-CA", { weekday: "short", month: "short", day: "numeric", timeZone: "UTC" }).format(new Date(Date.UTC(y, m - 1, dd, 12))).replace(/\./g, ""); };
const fmtDayY = (d) => { if (!/^\d{4}-\d\d-\d\d$/.test(d || "")) return d || ""; const [y, m, dd] = d.split("-").map(Number); return new Intl.DateTimeFormat("en-CA", { month: "short", day: "numeric", year: "numeric", timeZone: "UTC" }).format(new Date(Date.UTC(y, m - 1, dd, 12))).replace(/\./g, ""); };
const fmtVisitY = (r) => [fmtDayY(r.date), r.start ? fmt12(r.start) + (r.end && r.end !== r.start ? " to " + fmt12(r.end) : "") : ""].filter(Boolean).join(" · ");
const pdfName = (r) => `${r.no} ${String(r.property).replace(/[^\w .-]+/g, "")} ${r.date}.pdf`;
const fmtVisit = (r) => [fmtDay(r.date), r.start ? fmt12(r.start) + (r.end && r.end !== r.start ? " to " + fmt12(r.end) : "") : ""].filter(Boolean).join(" · ");
const fmtAt = (iso, withDay = true) => { const d = new Date(iso); if (isNaN(d)) return ""; return new Intl.DateTimeFormat("en-CA", { ...(withDay ? { month: "short", day: "numeric" } : {}), hour: "numeric", minute: "2-digit", timeZone: TZ }).format(d).replace(/\./g, "").replace(/\b(a|p)m\b/i, (m) => m.toUpperCase()); };
const fmtAtY = (iso) => { const d = new Date(iso); if (isNaN(d)) return ""; return new Intl.DateTimeFormat("en-CA", { month: "short", day: "numeric", year: "numeric", hour: "numeric", minute: "2-digit", timeZone: TZ }).format(d).replace(/\./g, "").replace(/\b(a|p)m\b/i, (m) => m.toUpperCase()); };
const street = (a) => String(a || "").split(",")[0].trim();
const cityOf = (a) => String(a || "").split(",").slice(1).join(",").trim();
const parseEmails = (v) => [...new Set(String(v || "").split(/[\s,;]+/).map((x) => x.trim().toLowerCase()).filter(Boolean))];
const checkEmails = (v) => { const list = parseEmails(v), bad = list.filter((x) => !EMAIL_RE.test(x)); return { list, bad, ok: list.length > 0 && bad.length === 0 && list.length <= 15 }; };
const sameList = (a, b) => a.length === b.length && a.every((x) => b.includes(x));
const STATUS = { awaiting: "Awaiting review", held: "Held", sent: "Sent", dismissed: "Not needed", archived: "Emailed to office", incoming: "Still uploading" };

function toast(msg) {
  document.querySelectorAll(".toast").forEach((x) => x.remove());
  const t = h("div", { class: "toast", role: "status" }, msg); document.body.append(t); setTimeout(() => t.remove(), 3600);
}
function dialog(build, cls = "") {
  const bg = h("div", { class: "dlg-bg" }), box = h("div", { class: `dlg ${cls}`, role: "dialog", "aria-modal": "true" });
  const close = () => { bg.remove(); document.removeEventListener("keydown", onKey); };
  const onKey = (e) => { if (e.key === "Escape" && !box.dataset.busy) close(); };
  bg.addEventListener("mousedown", (e) => { if (e.target === bg && !box.dataset.busy) close(); });
  document.addEventListener("keydown", onKey);
  build(box, close); bg.append(box); document.body.append(bg);
  const f = box.querySelector("[data-focus]"); if (f) f.focus();
  return close;
}

/* ---------- API ---------- */
async function api(path, body) {
  let r;
  try { r = await fetch(API + path, { method: body === undefined ? "GET" : "POST", headers: { ...(S.token ? { "x-manager": S.token } : {}), ...(body !== undefined ? { "content-type": "application/json" } : {}) }, body: body === undefined ? undefined : JSON.stringify(body), cache: "no-store" }); }
  catch { throw new Error("No connection. Check the internet and try again."); }
  const j = await r.json().catch(() => ({}));
  if (r.status === 401 && S.token) { signOut("You were signed out. Please sign in again."); throw Object.assign(new Error("Signed out"), { status: 401 }); }
  if (!r.ok) throw Object.assign(new Error(j.error || `Something went wrong (${r.status}).`), { status: r.status, data: j });
  return j;
}
function signOut(msg = "") {
  document.querySelectorAll(".toast").forEach((x) => x.remove());
  S.token = ""; S.reports = []; S.loaded = false; S.sel.clear(); S.log = null; S.notice = msg; sessionStorage.removeItem("office-token");
  document.querySelectorAll(".dlg-bg").forEach((x) => x.remove());
  closeViewer(); render();
}
async function refresh(quiet = false) {
  try {
    const j = await api("/api/review/list");
    S.reports = j.reports; S.loaded = true; S.loadedAt = Date.now(); S.replyTo = j.replyTo || ""; S.keepDays = j.keepDays || 0; S.head = j.head || "";
    if (j.me && j.me.name) S.name = j.me.name;
    for (const id of [...S.sel]) { const r = S.reports.find((x) => x.id === id); if (!r || !canSend(r) || r.status === "sent") S.sel.delete(id); }
    return true;
  } catch (e) { if (!quiet && e.status !== 401) toast(e.message); return false; }
}
const canSend = (r) => r.pdf && r.status !== "incoming";
const waitingCount = () => S.reports.filter((r) => r.status === "awaiting" || r.status === "incoming").length;
const ARCHIVED_SUB = "Not yet sent to a client";
// NK 12-20: right after sign-in, open the queue only when something is waiting; otherwise open All reports.
// Inside the session, Reports / All reports remembers the user's last pick (sessionStorage office-view).
const landing = () => sessionStorage.getItem("office-view") || (waitingCount() ? "#/" : "#/all");
const pickView = (hs) => { sessionStorage.setItem("office-view", hs); location.hash = hs; };
const byId = (id) => S.reports.find((x) => x.id === id);

/* ---------- PDF viewer ---------- */
const pdfCache = new Map();
async function loadPdf(id) {
  if (pdfCache.has(id)) return pdfCache.get(id);
  let r;
  try { r = await fetch(`${API}/api/review/pdf/${id}`, { headers: { "x-manager": S.token }, cache: "no-store" }); } catch { throw new Error("No connection. The PDF could not be opened."); }
  if (r.status === 401) { signOut("You were signed out. Please sign in again."); throw new Error("Signed out"); }
  if (!r.ok) throw new Error((await r.json().catch(() => ({}))).error || "The PDF could not be opened.");
  const buf = new Uint8Array(await r.arrayBuffer());
  const v = { buf, url: URL.createObjectURL(new Blob([buf], { type: "application/pdf" })) };
  pdfCache.set(id, v);
  if (pdfCache.size > 8) { const k = pdfCache.keys().next().value; URL.revokeObjectURL(pdfCache.get(k).url); pdfCache.delete(k); }
  return v;
}
let liveViewer = null;
function closeViewer() { if (liveViewer) { liveViewer.destroy(); liveViewer = null; } }
function viewer(r) {
  const ZOOMS = [1, 1.25, 1.5, 2];
  let doc = null, zi = 0, io = null, alive = true, cur = 1;
  const label = h("span", {}, "PDF report");
  const prev = h("button", { class: "pv-b", type: "button", "aria-label": "Previous page", disabled: true, onclick: () => go(cur - 1) }, "\u2039");
  const next = h("button", { class: "pv-b", type: "button", "aria-label": "Next page", disabled: true, onclick: () => go(cur + 1) }, "\u203a");
  const zout = h("button", { class: "pv-b", type: "button", "aria-label": "Smaller", disabled: true, onclick: () => zoom(zi - 1) }, "\u2212");
  const zin = h("button", { class: "pv-b", type: "button", "aria-label": "Larger", disabled: true, onclick: () => zoom(zi + 1) }, "+");
  const open = h("button", { class: "tlink", type: "button", disabled: true }, "Open in a new tab");
  const dl = h("a", { class: "tlink", hidden: true, download: pdfName(r) }, "Download");
  const pages = h("div", { class: "pv-pages" }), scroll = h("div", { class: "pv-scroll", tabindex: "0", "aria-label": `PDF report ${r.no}` }, pages);
  const el = h("div", { class: "rv-pdf" }, h("div", { class: "pv-bar" }, h("div", { class: "pv-g" }, prev, label, next), h("div", { class: "pv-g" }, zout, zin, open, dl)), scroll);
  const msg = (title, text) => pages.replaceChildren(h("div", { class: "pv-msg" }, h("b", {}, title), text));
  const boxes = () => [...pages.querySelectorAll(".pv-page")];
  const setCur = (n) => { cur = Math.max(1, Math.min(doc.numPages, n)); label.textContent = `Page ${cur} of ${doc.numPages}`; prev.disabled = cur <= 1; next.disabled = cur >= doc.numPages; };
  const go = (n) => { const b = boxes()[n - 1]; if (b) { scroll.scrollTo({ top: b.offsetTop - 14, behavior: "smooth" }); setCur(n); } };
  scroll.addEventListener("scroll", () => { if (!doc) return; const y = scroll.scrollTop + scroll.clientHeight * 0.35; let n = 1; boxes().forEach((b, i) => { if (b.offsetTop <= y) n = i + 1; }); if (n !== cur) setCur(n); }, { passive: true });
  async function paint(box) {
    if (box.dataset.done || !alive) return; box.dataset.done = "1";
    try {
      const pg = await doc.getPage(+box.dataset.n), v1 = pg.getViewport({ scale: 1 });
      const scale = Math.min((box.clientWidth / v1.width) * Math.min(window.devicePixelRatio || 1, 2), 2800 / v1.width);
      const vp = pg.getViewport({ scale }), cv = h("canvas", { role: "img", "aria-label": `Page ${box.dataset.n}` });
      cv.width = Math.floor(vp.width); cv.height = Math.floor(vp.height);
      await pg.render({ canvasContext: cv.getContext("2d"), viewport: vp }).promise;
      if (alive) box.prepend(cv);
    } catch { delete box.dataset.done; }
  }
  async function layout() {
    if (io) io.disconnect();
    const z = ZOOMS[zi]; pages.style.width = z === 1 ? "" : `${z * 100}%`; pages.style.maxWidth = `${900 * z}px`;
    io = new IntersectionObserver((es) => es.forEach((e) => { if (e.isIntersecting) paint(e.target); }), { root: scroll, rootMargin: "500px 0px" });
    const list = [];
    for (let n = 1; n <= doc.numPages; n++) {
      const v1 = (await doc.getPage(n)).getViewport({ scale: 1 });
      const box = h("div", { class: "pv-page", "data-n": n }, doc.numPages > 1 ? h("span", { class: "pv-n" }, `${n} / ${doc.numPages}`) : null);
      box.style.aspectRatio = `${v1.width} / ${v1.height}`; list.push(box);
    }
    if (!alive) return;
    pages.replaceChildren(...list); list.forEach((b) => io.observe(b));
    zout.disabled = zi <= 0; zin.disabled = zi >= ZOOMS.length - 1;
  }
  const zoom = (i) => { if (!doc || i < 0 || i >= ZOOMS.length) return; zi = i; const keep = cur; layout().then(() => { const b = boxes()[keep - 1]; if (b) scroll.scrollTop = b.offsetTop - 14; }); };
  if (!r.pdf) msg(r.status === "incoming" ? "Still uploading" : "The PDF is not on file here", r.status === "incoming" ? "The phone has not finished sending this report. It appears here by itself." : "This report was emailed to the office. Its PDF is in that email.");
  else {
    msg("Opening the report", "One moment.");
    loadPdf(r.id).then(async (v) => {
      if (!alive) return;
      open.disabled = false; open.onclick = () => window.open(v.url, "_blank", "noopener"); dl.hidden = false; dl.href = v.url;
      doc = await pdfjs.getDocument({ data: v.buf.slice(), isEvalSupported: false }).promise;
      if (!alive) { doc.destroy(); return; }
      await layout(); setCur(1);
    }).catch((e) => { if (alive) msg("The PDF could not be opened", e.message || "Try again."); });
  }
  return { el, destroy() { alive = false; if (io) io.disconnect(); if (doc) doc.destroy(); } };
}

/* ---------- sign-in ---------- */
// NK 12-20: office PIN only, no name. Every send / hold is recorded as the office (C.officeName).
function renderSignIn() {
  const err = h("p", { class: "err", role: "alert", hidden: !S.notice }, S.notice); S.notice = "";
  const pin = h("input", { class: "inp", id: "si-pin", type: "password", inputmode: "numeric", autocomplete: "off", maxlength: "6", placeholder: "4 to 6 digits" });
  const btn = h("button", { class: "btn block", type: "submit", disabled: true }, "Sign in");
  const check = () => { pin.value = pin.value.replace(/\D/g, "").slice(0, 6); btn.disabled = !/^\d{4,6}$/.test(pin.value); };
  pin.addEventListener("input", check);
  const form = h("form", { novalidate: true, onsubmit: async (e) => {
    e.preventDefault(); if (btn.disabled) return;
    btn.disabled = true; btn.textContent = "Checking"; err.hidden = true;
    try {
      const j = await api("/api/review/unlock", { tenant: C.tenant, key: C.key, pin: pin.value, name: C.officeName || "Office" });
      S.token = j.token; S.name = j.name; sessionStorage.setItem("office-token", j.token); sessionStorage.setItem("office-name", j.name); localStorage.removeItem("office-last-name");
      sessionStorage.removeItem("office-view"); sessionStorage.removeItem("office-tab"); S.tab = "awaiting";
      await refresh();
      const to = waitingCount() ? "#/" : "#/all";
      if (location.hash !== to) { history.replaceState(null, "", to); } render();
    } catch (e2) { err.textContent = e2.message; err.hidden = false; pin.value = ""; btn.textContent = "Sign in"; check(); pin.focus(); }
  } },
    h("label", { class: "field", for: "si-pin" }, h("span", {}, "Office PIN"), pin), err, btn);
  app.replaceChildren(h("main", { class: "signin" }, h("div", { class: "signin-box" },
    h("img", { class: "signin-logo", src: C.logo, alt: C.company }),
    h("p", { class: "caps is-accent" }, "Report review"), h("h1", {}, "Office sign-in"),
    h("p", { class: "signin-s" }, "Enter your office PIN to check each snow report, then send it to the client."), form,
    h("p", { class: "signin-f" }, "For office staff. Same PIN as Manage crew & sites."))));
  check(); pin.focus();
}

/* ---------- shell ---------- */
function mast(view) {
  return h("header", { class: "mast" }, h("img", { class: "mast-logo", src: C.logo, alt: C.company }),
    h("div", { class: "mast-r" },
      h("nav", { class: "nav", "aria-label": "Sections" },
        h("button", { type: "button", "data-nav": "list", class: view === "list" ? "on" : "", onclick: () => pickView("#/") }, "Reports"),
        h("button", { type: "button", "data-nav": "all", class: view === "all" ? "on" : "", onclick: () => pickView("#/all") }, "All reports"),
        h("button", { type: "button", "data-nav": "log", class: view === "log" ? "on" : "", onclick: () => { location.hash = "#/log"; } }, "Activity")),
      h("div", { class: "who" }, S.name, h("button", { type: "button", onclick: () => signOut() }, "Sign out"))));
}
function statusCell(r, sub = true, arc = false) {
  const s = h("span", { class: `st ${r.status}` }, r.status === "sent" ? tick() : h("i"), STATUS[r.status] || r.status);
  let d = ""; const at = arc ? fmtAtY : fmtAt; // the archive spans years, so its times carry the year
  if (r.status === "sent") d = `${at(r.sentAt)} by ${tx(r.sentBy)}${r.sends > 1 ? ` · sent ${r.sends} times` : ""}`;
  else if (r.status === "held" || r.status === "dismissed") d = `${at(r.updatedAt)} by ${tx(r.updatedBy)}`;
  else if (r.status === "awaiting" && !r.clientEmails.length) d = "No client email saved yet";
  else if (r.status === "archived") d = ARCHIVED_SUB;
  return sub && d ? [s, h("span", { class: "st-sub" }, d)] : s;
}
function filtered() {
  const q = S.q.trim().toLowerCase();
  return S.reports.filter((r) => {
    if (S.tab === "awaiting" ? !(r.status === "awaiting" || r.status === "incoming") : S.tab !== "all" && r.status !== S.tab) return false;
    if (S.client && r.client !== S.client) return false;
    if (S.from && r.date < S.from) return false;
    if (S.to && r.date > S.to) return false;
    return !q || [r.no, r.property, r.address, r.client, r.crew, (r.sentTo || []).join(" "), r.sentBy].join(" ").toLowerCase().includes(q);
  });
}

/* ---------- list ---------- */
function binBadge(r) {
  const b = r.saltBin;
  if (!b) return null;
  const label = b.count ? `${b.count} salt ${b.count === 1 ? "bin" : "bins"} · ${b.level}` : b.level;
  return h("span", { class: `bin-badge${b.refill ? " refill" : ""}` }, label, b.refill ? " · Refill needed" : "");
}
// Compare visit times, not upload order: a phone may have been offline overnight.
// A visit without a reading does not supersede a low one. No bin or a higher reading does.
function refillIds(reports) {
  const sites = new Map();
  for (const r of reports) {
    if (!r.saltBin || r.status === "incoming") continue;
    const site = (r.address || r.siteId || r.property).trim().toLowerCase();
    const when = `${r.date} ${r.start} ${r.receivedAt}`;
    if (!sites.has(site) || sites.get(site).when < when) sites.set(site, { when, r });
  }
  return new Set([...sites.values()].filter(x => x.r.saltBin.refill).map(x => x.r.id));
}
function exportReadings(rows) {
  const fields = [["Report", "Date", "Start", "End", "Client", "Property", "Address", "Crew", "Salt bin level", "Number of bins", "Refill needed"],
    ...rows.map(r => [r.no, r.date, r.start, r.end, r.client, r.property, r.address, r.crew,
      r.saltBin?.level ?? "", r.saltBin?.count ?? "", r.saltBin ? (r.saltBin.refill ? "Yes" : "No") : ""])];
  const quote = val => '"' + String(val ?? "").replace(/^([\s]*[=+@-])/, "'$1").replace(/"/g, '""') + '"';
  const csv = fields.map(row => row.map(quote).join(",")).join("\r\n");
  const url = URL.createObjectURL(new Blob(["\ufeff", csv], { type: "text/csv;charset=utf-8" }));
  const a = h("a", { href: url, download: "Snow reports.csv", hidden: true });
  document.body.append(a); a.click(); a.remove(); setTimeout(() => URL.revokeObjectURL(url), 30000);
}
function renderList() {
  const n = (k) => S.reports.filter((r) => r.status === k).length;
  const wait = n("awaiting"), body = h("div"), bulk = h("div");
  const TABS = [["awaiting", "Awaiting review", wait], ["held", "Held", n("held")], ["sent", "Sent", n("sent")], ["dismissed", "Not needed", n("dismissed")], ...(n("archived") ? [["archived", "Emailed to office", n("archived")]] : [])];
  if (!TABS.some((x) => x[0] === S.tab)) S.tab = "awaiting";
  const clients = [...new Set(S.reports.map((r) => r.client).filter(Boolean))].sort((a, b) => a.localeCompare(b));
  const drawBody = () => {
    const rows = filtered(), pick = rows.filter((r) => canSend(r) && r.status !== "sent" && r.status !== "dismissed");
    if (!rows.length) {
      const first = !S.reports.length, plain = S.tab === "awaiting" && !S.q && !S.client && !S.from && !S.to;
      if (!first && plain) {
        body.replaceChildren(h("div", { class: "empty", "data-empty": "queue" }, h("h2", {}, "No new reports to review."),
          h("p", {}, h("button", { class: "btn sm", type: "button", "data-seeall": "", onclick: () => pickView("#/all") }, `See all reports (${S.reports.length}) \u2192`))));
        return;
      }
      body.replaceChildren(h("div", { class: "empty" }, h("h2", {}, first ? "No reports yet" : S.tab === "awaiting" && !S.q && !S.client && !S.from && !S.to ? "Nothing is waiting" : "No reports match"),
        h("p", {}, first ? "Reports appear here as soon as a crew sends one from the app." : S.tab === "awaiting" && !S.q && !S.client && !S.from && !S.to ? "Every report has been looked at. New ones appear here by themselves." : "Try another tab, or clear the search and filters.")));
    } else {
      const all = h("input", { class: "ck", type: "checkbox", "aria-label": "Select all", checked: pick.length > 0 && pick.every((r) => S.sel.has(r.id)), disabled: !pick.length,
        onchange: (e) => { pick.forEach((r) => (e.target.checked ? S.sel.add(r.id) : S.sel.delete(r.id))); drawBody(); } });
      body.replaceChildren(h("table", { class: "tbl" },
        h("thead", {}, h("tr", {}, h("th", {}, all), h("th", {}, "Report"), h("th", {}, "Property"), h("th", {}, "Client"), h("th", {}, "Crew"), h("th", {}, "Visit"), h("th", {}, "Status"), h("th", {}))),
        h("tbody", {}, rows.map((r) => h("tr", { "data-id": r.id, onclick: (e) => { if (e.target.closest(".c-ck")) return; S.back = "#/"; location.hash = `#/r/${r.id}`; } },
          h("td", { class: "c-ck" }, h("input", { class: "ck", type: "checkbox", "aria-label": `Select ${r.no}`, checked: S.sel.has(r.id), disabled: !pick.includes(r), onchange: (e) => { e.target.checked ? S.sel.add(r.id) : S.sel.delete(r.id); drawBody(); } })),
          h("td", { class: "c-no" }, r.no),
          h("td", { class: "c-prop" }, h("b", {}, street(r.address) || r.property), h("span", { class: "c-sub" }, cityOf(r.address)), binBadge(r)),
          h("td", { class: "c-client" }, r.client), h("td", { class: "c-crew" }, r.crew), h("td", { class: "c-when" }, fmtVisit(r)),
          h("td", { class: "c-st" }, statusCell(r)), h("td", { class: "c-go", "aria-hidden": "true" }, "\u203a"))))));
    }
    const k = S.sel.size;
    bulk.replaceChildren(k ? h("div", { class: "bulk" }, h("div", { class: "wrap bulk-in" }, h("span", {}, `${plural(k, "report")} selected`),
      h("div", { class: "bulk-a" }, h("button", { class: "tlink", type: "button", onclick: () => { S.sel.clear(); drawBody(); } }, "Clear"),
        h("button", { class: "btn sm", type: "button", "data-bulk": "", onclick: () => bulkSend([...S.sel].map(byId).filter(Boolean)) }, `Review and send ${plural(k, "report")}`)))) : "");
  };
  const tabs = h("div", { class: "tabs", role: "tablist" }, TABS.map(([k, t, c]) => h("button", { type: "button", role: "tab", "aria-selected": String(S.tab === k), class: S.tab === k ? "on" : "", "data-tab": k, title: k === "archived" ? ARCHIVED_SUB : null, onclick: () => { S.tab = k; sessionStorage.setItem("office-tab", k); renderList(); } }, t, h("small", {}, c))));
  const filters = h("div", { class: "filters" },
    h("input", { class: "inp f-q", type: "search", placeholder: "Search report, property, crew", "aria-label": "Search", value: S.q, oninput: (e) => { S.q = e.target.value; drawBody(); } }),
    h("select", { class: "inp f-sel", "aria-label": "Client", onchange: (e) => { S.client = e.target.value; drawBody(); } }, h("option", { value: "" }, "All clients"), clients.map((c) => h("option", { value: c, selected: S.client === c }, c))),
    h("label", { class: "f-d" }, h("span", {}, "From"), h("input", { class: "inp f-date", type: "date", required: true, "aria-label": "From date", value: S.from, onchange: (e) => { S.from = e.target.value; drawBody(); } })),
    h("label", { class: "f-d" }, h("span", {}, "To"), h("input", { class: "inp f-date", type: "date", required: true, "aria-label": "To date", value: S.to, onchange: (e) => { S.to = e.target.value; drawBody(); } })));
  const upd = h("button", { type: "button", onclick: async (e) => { e.target.textContent = "Refreshing"; await refresh(); renderList(); } }, "Refresh");
  drawBody();
  app.replaceChildren(h("div", { class: "wrap" }, mast("list"),
    h("section", { class: "hero" }, h("div", {}, h("p", { class: "caps is-accent" }, "Report review"), h("h1", {}, wait ? `${plural(wait, "report")} awaiting review` : "No reports awaiting review")),
      h("div", { class: "hero-r" }, h("div", { class: "hero-fig" }, h("button", { class: "hero-l", type: "button", "data-onfile": "", onclick: () => pickView("#/all") }, `${plural(S.reports.length, "report")} on file`), " \u00b7 ", `${n("sent")} sent to clients`), h("div", { class: "hero-sub" }, `Updated ${fmtAt(S.loadedAt, false)} · `, upd))),
    h("div", { class: "bar" }, tabs, filters), body,
    h("footer", { class: "foot" }, h("span", {}, "Nothing is sent to a client until someone here presses Send."), h("span", {}, S.keepDays ? `A PDF stays on file for ${S.keepDays} days after it is sent or marked not needed.` : ["Every report PDF is kept on file permanently. ", h("button", { class: "foot-l", type: "button", onclick: () => { location.hash = "#/all"; } }, "All reports")]))), bulk);
}

/* ---------- all reports (the archive: every report, every PDF, kept permanently) ---------- */
const PAGE = 25;
const MONTHS = ["January", "February", "March", "April", "May", "June", "July", "August", "September", "October", "November", "December"];
const isDay = (d) => /^\d{4}-\d\d-\d\d$/.test(d || "");
// a winter season runs July to June, so one season is never split across two years
const seasonOf = (d) => { const y = +d.slice(0, 4), a = +d.slice(5, 7) >= 7 ? y : y - 1; return `${a}-${String((a + 1) % 100).padStart(2, "0")}`; };
const ARC_STATUS = [["awaiting", "Awaiting review"], ["sent", "Sent"], ["held", "Held"], ["dismissed", "Not needed"], ["archived", "Emailed to office"]];
const arcKey = (r) => (r.status === "incoming" ? "awaiting" : r.status);
const arcActive = () => { const A = S.arc; return !!(A.q.trim() || A.status || A.refill || A.client || A.period || A.from || A.to); };
function arcBase() { // every filter except the status, so the status counts follow the search
  const A = S.arc, words = A.q.trim().toLowerCase().split(/\s+/).filter(Boolean);
  const low = A.refill ? refillIds(S.reports) : null;
  return S.reports.filter((r) => {
    if (low && !low.has(r.id)) return false;
    const day = isDay(r.date);
    if (!day && (A.period || A.from || A.to)) return false;
    if (A.client && r.client !== A.client) return false;
    if (A.period && (A.period.startsWith("s:") ? seasonOf(r.date) : r.date.slice(0, 7)) !== A.period.slice(2)) return false;
    if (A.from && r.date < A.from) return false;
    if (A.to && r.date > A.to) return false;
    if (!words.length) return true;
    const hay = [r.no, String(r.no).replace(/[^a-z0-9]/gi, ""), r.property, r.address, r.client, r.crew, r.date, fmtDayY(r.date), day ? MONTHS[+r.date.slice(5, 7) - 1] : "", (r.sentTo || []).join(" "), r.sentBy].join(" ").toLowerCase();
    return words.every((w) => hay.includes(w));
  }).sort((a, b) => String(b.date).localeCompare(String(a.date)) || String(b.start).localeCompare(String(a.start)) || String(b.receivedAt).localeCompare(String(a.receivedAt)));
}
function arcRows() { const b = arcBase(); return S.arc.status ? b.filter((r) => arcKey(r) === S.arc.status) : b; }
async function downloadPdf(r, btn) {
  const t = btn.textContent; btn.disabled = true; btn.textContent = "Preparing";
  try { const v = await loadPdf(r.id); const a = h("a", { href: v.url, download: pdfName(r), hidden: true }); document.body.append(a); a.click(); a.remove(); }
  catch (e) { if (e.message !== "Signed out") toast(e.message); }
  btn.disabled = false; btn.textContent = t;
}
function pager(page, pages, go) {
  if (pages <= 1) return null;
  const out = []; let prev = 0;
  for (let n = 1; n <= pages; n++) {
    if (!(n === 1 || n === pages || Math.abs(n - page) <= 1)) continue;
    if (n - prev > 1) out.push(h("span", { class: "pg-gap", "aria-hidden": "true" }, "\u2026"));
    out.push(h("button", { type: "button", class: n === page ? "on" : "", "aria-current": n === page ? "page" : null, "aria-label": `Page ${n}`, "data-page": n, onclick: () => go(n) }, n)); prev = n;
  }
  return h("nav", { class: "pager", "aria-label": "Pages" },
    h("button", { class: "tlink", type: "button", "data-prev": "", disabled: page <= 1, onclick: () => go(page - 1) }, "Previous"), h("div", { class: "pg-n" }, out),
    h("button", { class: "tlink", type: "button", "data-next": "", disabled: page >= pages, onclick: () => go(page + 1) }, "Next"));
}
function renderAll() {
  const A = S.arc, body = h("div"), chips = h("div", { class: "chips", role: "group", "aria-label": "Status" }), meta = h("div", { class: "arc-meta" });
  const days = S.reports.map((r) => r.date).filter(isDay);
  const seasons = [...new Set(days.map(seasonOf))].sort().reverse(), months = [...new Set(days.map((d) => d.slice(0, 7)))].sort().reverse();
  const clients = [...new Set(S.reports.map((r) => r.client).filter(Boolean))].sort((a, b) => a.localeCompare(b));
  const clear = h("button", { class: "tlink", type: "button", "data-clear": "", onclick: () => { S.arc = { q: "", status: "", client: "", period: "", from: "", to: "", page: 1 }; renderAll(); } }, "Clear filters");
  const set = (k, v) => { A[k] = v; A.page = 1; draw(); };
  const chip = (k, label, n) => h("button", { type: "button", class: `chip${A.status === k ? " on" : ""}`, "aria-pressed": String(A.status === k), "data-chip": k || "all", title: k === "archived" ? ARCHIVED_SUB : null, onclick: () => set("status", k) },
    k ? h("span", { class: `st ${k}` }, k === "sent" ? tick() : h("i")) : null, label, h("small", {}, n));
  function draw() {
    const base = arcBase(), rows = A.status ? base.filter((r) => arcKey(r) === A.status) : base;
    const pages = Math.max(1, Math.ceil(rows.length / PAGE)); A.page = Math.min(Math.max(1, A.page | 0), pages);
    const from = (A.page - 1) * PAGE, slice = rows.slice(from, from + PAGE);
    chips.replaceChildren(chip("", "All", base.length), ...ARC_STATUS.map(([k, t]) => chip(k, t, base.filter((r) => arcKey(r) === k).length)));
    const low = h("button", { type: "button", class: `chip${A.refill ? " on" : ""}`, "data-refill": "", "aria-pressed": String(!!A.refill),
      title: "Most recent salt bin reading for each property", onclick: () => set("refill", !A.refill) }, "Bins needing refill");
    const csv = h("button", { type: "button", class: "tlink", disabled: !rows.length, "data-csv": "", onclick: () => exportReadings(rows) }, "Export CSV");
    binTools.replaceChildren(low, A.refill ? h("span", {}, "Latest reading per property") : null, csv);
    clear.hidden = !arcActive();
    meta.replaceChildren(h("span", { "data-count": "" }, rows.length ? `${from + 1} to ${from + slice.length} of ${plural(rows.length, "report")}` : "0 reports", " \u00b7 newest first"), clear);
    if (!rows.length) {
      body.replaceChildren(h("div", { class: "empty" }, h("h2", {}, S.reports.length ? "No reports match" : "No reports yet"), h("p", {}, S.reports.length ? "Change the search or clear the filters." : "Reports appear here as soon as a crew sends one from the app.")));
      return;
    }
    const go = (n) => { A.page = n; draw(); window.scrollTo({ top: Math.max(0, chips.getBoundingClientRect().top + window.scrollY - 16) }); };
    body.replaceChildren(...[h("table", { class: "tbl arc" },
      h("thead", {}, h("tr", {}, h("th", {}, "Report"), h("th", {}, "Property"), h("th", {}, "Client"), h("th", {}, "Crew"), h("th", {}, "Visit"), h("th", {}, "Status"), h("th", { class: "c-pdf" }, "PDF"))),
      h("tbody", {}, slice.map((r) => h("tr", { "data-id": r.id, onclick: (e) => { if (e.target.closest("[data-dl]")) return; S.back = "#/all"; location.hash = `#/r/${r.id}`; } },
        h("td", { class: "c-no" }, r.no),
        h("td", { class: "c-prop" }, h("b", {}, street(r.address) || r.property), h("span", { class: "c-sub" }, cityOf(r.address)), binBadge(r)),
        h("td", { class: "c-client" }, r.client), h("td", { class: "c-crew" }, r.crew), h("td", { class: "c-when" }, fmtVisitY(r)),
        h("td", { class: "c-st" }, statusCell(r, true, true)),
        h("td", { class: "c-pdf" }, r.pdf ? [h("button", { class: "tlink", type: "button", "data-open": "", "aria-label": `Open report ${r.no}` }, "Open"),
          h("button", { class: "tlink", type: "button", "data-dl": "", "aria-label": `Download the PDF of report ${r.no}`, onclick: (e) => downloadPdf(r, e.currentTarget) }, "Download")]
          : h("span", { class: "c-sub" }, r.status === "incoming" ? "Still uploading" : "Not on file")))))),
      pager(A.page, pages, go)].filter(Boolean)); // pager() is null on a single page; replaceChildren would print "null"
  }
  const filters = h("div", { class: "arc-bar" },
    h("input", { class: "inp f-q", type: "search", placeholder: "Search report no., property, client, crew or date", "aria-label": "Search all reports", value: A.q, oninput: (e) => set("q", e.target.value) }),
    h("select", { class: "inp f-sel", "aria-label": "Client", onchange: (e) => set("client", e.target.value) }, h("option", { value: "" }, "All clients"), clients.map((c) => h("option", { value: c, selected: A.client === c }, c))),
    h("select", { class: "inp f-sel", "aria-label": "Month or season", "data-period": "", onchange: (e) => set("period", e.target.value) }, h("option", { value: "" }, "All dates"),
      seasons.length ? h("optgroup", { label: "Season" }, seasons.map((x) => h("option", { value: `s:${x}`, selected: A.period === `s:${x}` }, `Winter ${x}`))) : null,
      months.length ? h("optgroup", { label: "Month" }, months.map((x) => h("option", { value: `m:${x}`, selected: A.period === `m:${x}` }, `${MONTHS[+x.slice(5) - 1]} ${x.slice(0, 4)}`))) : null),
    h("label", { class: "f-d" }, h("span", {}, "From"), h("input", { class: "inp f-date", type: "date", required: true, "aria-label": "From date", value: A.from, onchange: (e) => set("from", e.target.value) })),
    h("label", { class: "f-d" }, h("span", {}, "To"), h("input", { class: "inp f-date", type: "date", required: true, "aria-label": "To date", value: A.to, onchange: (e) => set("to", e.target.value) })));
  const upd = h("button", { type: "button", onclick: async (e) => { e.target.textContent = "Refreshing"; await refresh(); renderAll(); } }, "Refresh");
  const binTools = h("div", { class: "bin-tools" });
  const withPdf = S.reports.filter((r) => r.pdf).length;
  draw();
  app.replaceChildren(h("div", { class: "wrap" }, mast("all"),
    h("section", { class: "hero" }, h("div", {}, h("p", { class: "caps is-accent" }, "Archive"), h("h1", {}, "All reports")),
      h("div", { class: "hero-r" }, h("div", { class: "hero-fig", "data-onfile": "" }, `${plural(S.reports.length, "report")} on file`), h("div", { class: "hero-sub" }, `${withPdf === S.reports.length ? "Every PDF" : `${withPdf} PDFs`} kept permanently \u00b7 Updated ${fmtAt(S.loadedAt, false)} \u00b7 `, upd))),
    chips, binTools, filters, meta, body,
    h("footer", { class: "foot" }, h("span", {}, "Every report and its PDF is kept on file permanently. Nothing is removed."), h("span", {}, "Times are Eastern."))));
}

/* ---------- one report ---------- */
function sendForm(r, onSent) {
  const saved = r.clientEmails, start = saved.length ? saved : r.status === "sent" ? r.sentTo : [];
  const to = h("textarea", { class: "inp", id: "to", rows: "2", spellcheck: "false", autocapitalize: "off", autocomplete: "off", placeholder: "name@company.com", "aria-describedby": "to-hint" }, start.join(", "));
  const list = h("ul", { class: "to-list" });
  const use = !saved.length && r.suggested.length ? h("button", { class: "tlink", type: "button", "data-use": "", onclick: () => { to.value = (r.suggested || []).join(", "); check(); to.focus(); } }, "Use it") : null;
  const hint = h("p", { class: "hint", id: "to-hint" }, saved.length ? "Saved for this property. You can change it for this send." : start.length ? "The address this report was sent to. You can change it." : "No client email is saved for this property yet. Type it here. Separate several addresses with a comma.",
    use ? h("span", { class: "hint-s" }, `Other ${tx(r.client)} properties use ${(r.suggested || []).join(", ")}. `, use) : null);
  const save = h("input", { class: "ck", type: "checkbox", id: "save", checked: !saved.length });
  const saveRow = h("label", { class: "tick", for: "save" }, save, h("span", {}, saved.length ? "Save this as the client email for this property" : "Save this email for this property"));
  const note = h("textarea", { class: "inp", id: "note", rows: "2", maxlength: "600", placeholder: "Optional. Shown above the report details in the email." });
  const again = r.status === "sent";
  const btn = h("button", { class: "btn block", type: "button", "data-send": "", disabled: true }, again ? "Send again" : "Send to client");
  const check = () => {
    const c = checkEmails(to.value);
    list.replaceChildren(...c.list.map((x) => (EMAIL_RE.test(x) ? h("li", {}, tick(), x) : h("li", { class: "bad" }, `${x} is not a full email address`))));
    saveRow.hidden = !c.ok || sameList(c.list, saved);
    btn.disabled = !c.ok; return c;
  };
  to.addEventListener("input", check);
  btn.addEventListener("click", () => {
    const c = check(); if (!c.ok) return;
    const doSave = !saveRow.hidden && save.checked;
    confirmSend(r, c.list, note.value.trim(), doSave, again, onSent);
  });
  check();
  return [h("label", { class: "lab", for: "to" }, "To"), to, list, hint, saveRow,
    h("label", { class: "lab", for: "note" }, "Note to the client"), note, h("div", { class: "send-bar" }, btn)];
}
function confirmSend(r, list, note, doSave, again, onSent) {
  dialog((box, close) => {
    const err = h("p", { class: "err", role: "alert", hidden: true });
    const go = h("button", { class: "btn", type: "button", "data-confirm": "", "data-focus": "" }, again ? "Send again" : "Send");
    const cancel = h("button", { class: "tlink", type: "button", onclick: close }, "Cancel");
    go.addEventListener("click", async () => {
      go.disabled = true; cancel.disabled = true; go.textContent = "Sending"; box.dataset.busy = "1"; err.hidden = true;
      try { const j = await api("/api/review/send", { id: r.id, to: list, note, save: doSave, resend: again }); delete box.dataset.busy; close(); toast(`Report ${r.no} sent to ${j.to.join(", ")}`); await refresh(true); onSent(); }
      catch (e) { delete box.dataset.busy; if (e.status === 401) return; err.textContent = e.message; err.hidden = false; go.disabled = false; cancel.disabled = false; go.textContent = again ? "Send again" : "Send"; if (e.data && e.data.sent) { await refresh(true); } }
    });
    box.append(h("p", { class: "caps is-accent" }, again ? "Send again" : "Confirm"), h("h3", { "data-confirm-text": "" }, `Send report ${r.no} to ${list.join(", ")}?`),
      h("p", {}, `${street(r.address) || r.property} · ${fmtVisit(r)}`),
      h("p", {}, `The PDF report is attached.${S.replyTo ? ` Replies go to ${S.replyTo}.` : ""}${doSave ? " This email is saved for the property." : ""}`),
      note ? h("p", {}, "Your note: ", note) : null, err, h("div", { class: "dlg-a" }, cancel, go));
  });
}
const LOG_LABEL = { sent: "Sent to client", resent: "Sent again", held: "Put on hold", not_needed: "Marked not needed", reopened: "Moved back to awaiting review", pdf_removed: "PDF removed" };
const logLabel = (l) => (l.status === "failed" ? "Send did not go through" : LOG_LABEL[l.action] || l.action);
async function renderReport(id) {
  if (!S.loaded) await refresh();
  const r = byId(id);
  if (!r) { location.hash = S.back; return; }
  closeViewer();
  const fromAll = S.back === "#/all", near = fromAll ? arcRows() : filtered();
  const order = near.some((x) => x.id === id) ? near : S.reports, i = order.findIndex((x) => x.id === id);
  const goTo = (x) => { if (x) location.hash = `#/r/${x.id}`; };
  const side = h("aside", { class: "rv-side" });
  const hist = h("ul", { class: "hist" }, h("li", {}, h("span", {}, "Loading")));
  const setStatus = async (st, msg) => { try { await api("/api/review/status", { id: r.id, status: st }); toast(msg); await refresh(true); const nx = st === "awaiting" ? null : order.slice(i + 1).concat(order.slice(0, i)).find((x) => x.status === "awaiting" && x.id !== r.id); if (nx) goTo(nx); else renderReport(r.id); } catch (e) { if (e.status !== 401) toast(e.message); } };
  const afterSend = () => { const nx = order.slice(i + 1).concat(order.slice(0, i)).map((x) => byId(x.id)).find((x) => x && x.status === "awaiting"); if (nx) goTo(nx); else renderReport(r.id); };
  const sendable = canSend(r);
  const now = r.status === "sent" ? h("p", { class: "now" }, h("b", {}, "Sent"), ` to ${(r.sentTo || []).join(", ")} by ${tx(r.sentBy)}, ${fmtAt(r.sentAt)} ET.`)
    : r.status === "held" ? h("p", { class: "now" }, h("b", {}, "On hold"), ` since ${fmtAt(r.updatedAt)} ET (${tx(r.updatedBy)}). It is not sent until someone presses Send.`)
    : r.status === "dismissed" ? h("p", { class: "now" }, h("b", {}, "Not needed"), `. Marked by ${tx(r.updatedBy)}, ${fmtAt(r.updatedAt)} ET.`)
    : r.status === "archived" ? h("p", { class: "now" }, r.pdf ? "This report came in before the review page was switched on. It was emailed to the office only and has not been sent to the client. You can send it from here." : "This report came in before the review page was switched on. It was emailed to the office and its PDF is not on file here.")
    : r.status === "incoming" ? h("p", { class: "now" }, "The phone has not finished sending this report yet.") : null;
  const other = h("div", { class: "acts" },
    r.status === "awaiting" && sendable ? h("button", { class: "tlink", type: "button", "data-hold": "", onclick: () => setStatus("held", `Report ${r.no} is on hold`) }, "Hold") : null,
    (r.status === "awaiting" || r.status === "held") && sendable ? h("button", { class: "tlink", type: "button", "data-dismiss": "", onclick: () => setStatus("dismissed", `Report ${r.no} marked not needed`) }, "Not needed") : null,
    r.status === "held" || r.status === "dismissed" ? h("button", { class: "tlink", type: "button", "data-reopen": "", onclick: () => setStatus("awaiting", `Report ${r.no} is back in awaiting review`) }, "Move back to awaiting review") : null);
  side.append(h("p", { class: "caps is-accent" }, `Report ${r.no}`), h("h2", {}, street(r.address) || r.property), h("p", { class: "rv-addr" }, cityOf(r.address)), binBadge(r),
    h("dl", { class: "kv" }, [["Client", r.client], ["Crew", r.crew], ["Visit", fmtVisit(r)], ["Received", `${fmtAt(r.receivedAt)} ET`]].filter((x) => x[1]).map(([k, v]) => h("div", {}, h("dt", {}, k), h("dd", { "data-kv": k }, v)))),
    h("section", { class: "sec" }, h("div", { class: "sec-h" }, h("i", {}, "01"), h("b", {}, r.status === "sent" ? "Sent" : "Send to the client")), now,
      sendable && r.status !== "dismissed" ? sendForm(r, afterSend) : null, other.childNodes.length ? other : null),
    h("section", { class: "sec" }, h("div", { class: "sec-h" }, h("i", {}, "02"), h("b", {}, "History")), hist));
  const v = viewer(r); liveViewer = v;
  app.replaceChildren(h("div", { class: "wrap" }, mast(fromAll ? "all" : "list"),
    h("div", { class: "rv-top" }, h("button", { class: "tlink", type: "button", "data-back": "", onclick: () => { location.hash = S.back; } }, fromAll ? "\u2039 All reports" : "\u2039 Reports"),
      h("div", { class: "rv-nav" }, h("span", {}, `${i + 1} of ${order.length}`),
        h("button", { class: "tlink", type: "button", disabled: i <= 0, onclick: () => goTo(order[i - 1]) }, "Previous"),
        h("button", { class: "tlink", type: "button", disabled: i >= order.length - 1, onclick: () => goTo(order[i + 1]) }, "Next"))),
    h("div", { class: "rv" }, v.el, side)));
  window.scrollTo(0, 0);
  try {
    const d = await api(`/api/review/report/${r.id}`);
    if (!byId(id) || liveViewer !== v) return;
    const items = d.log.map((l) => h("li", {}, logLabel(l), (l.to || []).length ? h("em", {}, (l.to || []).join(", ")) : null, l.note ? h("em", {}, `Note: ${tx(l.note)}`) : null, h("span", {}, `${fmtAt(l.at)} ET · ${tx(l.by)}`)));
    if (d.office) items.push(h("li", {}, "Office copy emailed", h("em", {}, d.office.to.join(", ")), h("span", {}, `${fmtAt(d.office.at)} ET · automatic`)));
    items.push(h("li", {}, "Report received from the crew", h("span", {}, `${fmtAt(r.receivedAt)} ET · ${tx(r.crew)}`)));
    hist.replaceChildren(...items);
  } catch (e) { if (e.status !== 401) hist.replaceChildren(h("li", {}, h("span", {}, "The history could not be loaded."))); }
}

/* ---------- send several ---------- */
function bulkSend(reports) {
  let rows = reports.filter((r) => canSend(r) && r.status !== "sent").map((r) => ({ r, to: r.clientEmails.join(", "), res: "" }));
  dialog((box, close) => {
    const step1 = () => {
      const send = h("button", { class: "btn", type: "button", "data-bulk-next": "" }, "Continue");
      const upd = () => { send.disabled = !rows.length || rows.some((x) => !checkEmails(x.to).ok); };
      const tb = h("tbody", {}, rows.map((x) => {
        const inp = h("input", { class: "inp", type: "text", spellcheck: "false", autocapitalize: "off", autocomplete: "off", placeholder: "Type the client's email", "aria-label": `To, report ${x.r.no}`, value: x.to });
        const m = h("div", { class: "bk-res" });
        const ck = () => { x.to = inp.value; const c = checkEmails(x.to); m.className = `bk-res${c.bad.length ? " bad" : ""}`; m.textContent = c.bad.length ? `${c.bad[0]} is not a full email address` : !c.list.length ? "Needs an email address" : ""; upd(); };
        inp.addEventListener("input", ck); setTimeout(ck);
        return h("tr", {}, h("td", {}, h("span", { class: "c-no" }, x.r.no), h("span", { class: "c-sub" }, street(x.r.address) || x.r.property), h("span", { class: "c-sub" }, fmtVisit(x.r))), h("td", {}, inp, m),
          h("td", {}, h("button", { class: "tlink", type: "button", onclick: () => peek(x.r) }, "View PDF"), " \u00a0 ", h("button", { class: "tlink", type: "button", onclick: () => { rows = rows.filter((y) => y !== x); S.sel.delete(x.r.id); rows.length ? step1() : (close(), render()); } }, "Remove")));
      }));
      send.addEventListener("click", step2);
      box.replaceChildren(h("p", { class: "caps is-accent" }, "Send selected"), h("h3", {}, `${plural(rows.length, "report")} to send`), h("p", {}, "Open each PDF and check the client's email before you continue."),
        h("table", { class: "bk" }, tb), h("div", { class: "dlg-a" }, h("button", { class: "tlink", type: "button", onclick: close }, "Cancel"), send));
      upd();
    };
    const step2 = () => {
      const go = h("button", { class: "btn", type: "button", "data-bulk-send": "", "data-focus": "" }, `Send ${plural(rows.length, "report")}`);
      const back = h("button", { class: "tlink", type: "button", onclick: step1 }, "Back");
      const lis = rows.map((x) => { x.li = h("li", {}, `Report ${x.r.no} to ${checkEmails(x.to).list.join(", ")}`, h("small", {}, street(x.r.address) || x.r.property)); return x.li; });
      go.addEventListener("click", async () => {
        if (go.dataset.done) { close(); render(); return; }
        go.disabled = true; back.disabled = true; box.dataset.busy = "1"; go.textContent = "Sending";
        let ok = 0;
        for (const x of rows) {
          const sm = x.li.querySelector("small");
          try { await api("/api/review/send", { id: x.r.id, to: checkEmails(x.to).list, note: "", save: false, resend: false }); ok++; S.sel.delete(x.r.id); sm.textContent = "Sent"; }
          catch (e) { if (e.status === 401) return; sm.textContent = `Not sent. ${e.message}`; sm.style.color = "var(--bad)"; }
        }
        delete box.dataset.busy; await refresh(true);
        box.querySelector("h3").textContent = ok === rows.length ? `${plural(ok, "report")} sent` : `${ok} of ${rows.length} sent`;
        go.disabled = false; go.textContent = "Done"; go.dataset.done = "1"; back.hidden = true;
      });
      box.replaceChildren(h("p", { class: "caps is-accent" }, "Confirm"), h("h3", {}, `Send ${plural(rows.length, "report")}?`), h("ul", { class: "dlg-to" }, lis),
        h("p", {}, `Each PDF report is attached.${S.replyTo ? ` Replies go to ${S.replyTo}.` : ""}`), h("div", { class: "dlg-a" }, back, go));
      go.focus();
    };
    step1();
  }, "wide");
}
function peek(r) {
  dialog((box, close) => {
    const v = viewer(r);
    v.el.style.position = "static"; v.el.style.height = "auto"; v.el.style.flex = "1"; v.el.style.minHeight = "0"; v.el.style.borderRight = "0";
    const bar = h("div", { class: "rv-top wrap" }, h("span", { class: "c-no" }, `${r.no} · ${street(r.address) || r.property}`), h("button", { class: "tlink", type: "button", "data-focus": "", onclick: () => { v.destroy(); close(); } }, "Close"));
    bar.style.width = "100%"; v.el.querySelector(".pv-bar").style.paddingLeft = "22px";
    box.append(bar, v.el);
  }, "full");
}

/* ---------- activity ---------- */
async function renderLog() {
  const body = h("div", {}, h("div", { class: "empty" }, h("p", {}, "Loading")));
  app.replaceChildren(h("div", { class: "wrap" }, mast("log"),
    h("section", { class: "hero" }, h("div", {}, h("p", { class: "caps is-accent" }, "Activity"), h("h1", {}, "Who sent what, and when")), h("div", { class: "hero-r" }, h("div", { class: "hero-sub" }, "Every send, hold and change is kept here."))), body));
  try {
    const j = await api("/api/review/log"); S.log = j.log;
    if (location.hash !== "#/log") return;
    body.replaceChildren(!j.log.length ? h("div", { class: "empty" }, h("h2", {}, "Nothing yet"), h("p", {}, "Sends and holds appear here as they happen."))
      : h("table", { class: "tbl log" }, h("thead", {}, h("tr", {}, h("th", {}, "When"), h("th", {}, "Report"), h("th", {}, "Property"), h("th", {}, "What"), h("th", {}, "To"), h("th", {}, "By"))),
        h("tbody", {}, j.log.map((l) => h("tr", { onclick: () => { location.hash = `#/r/${l.id}`; } }, h("td", { class: "c-when" }, `${fmtAt(l.at)} ET`), h("td", { class: "c-no" }, l.no),
          h("td", { class: "c-prop" }, street(l.address) || l.property), h("td", {}, logLabel(l), l.note ? h("span", { class: "c-sub" }, `Note: ${tx(l.note)}`) : null), h("td", { class: "c-to" }, (l.to || []).join(", ")), h("td", {}, l.by))))));
  } catch (e) { if (e.status !== 401) body.replaceChildren(h("div", { class: "empty" }, h("p", {}, e.message))); }
}

/* ---------- routing ---------- */
async function render() {
  if (!S.token) { renderSignIn(); return; }
  if (!S.loaded && !(await refresh())) { if (S.token) app.replaceChildren(h("div", { class: "wrap" }, mast("list"), h("div", { class: "empty" }, h("h2", {}, "The reports could not be loaded"), h("p", {}, h("button", { class: "tlink", type: "button", onclick: render }, "Try again"))))); return; }
  const m = location.hash.match(/^#\/r\/([0-9A-Z]{26})$/);
  if (m) return renderReport(m[1]);
  closeViewer();
  if (location.hash === "#/log") return renderLog();
  if (location.hash === "#/all") return renderAll();
  if (location.hash === "" || location.hash === "#") { const to = landing(); if (to === "#/all") { history.replaceState(null, "", "#/all"); return renderAll(); } }
  renderList();
}
window.addEventListener("hashchange", () => { document.querySelectorAll(".dlg-bg").forEach((x) => x.remove()); render(); });
/* Every minute: one very small "has anything changed" question; the full list is fetched again only when it has
   (or while a report is still uploading). Keeps the page light however long the archive gets. */
setInterval(async () => {
  const hs = location.hash, onList = hs === "" || hs === "#/", onAll = hs === "#/all";
  if (!S.token || document.visibilityState !== "visible" || document.querySelector(".dlg-bg") || !(onList || onAll) || S.sel.size || ["INPUT", "SELECT", "TEXTAREA"].includes(document.activeElement.tagName)) return;
  let changed = S.reports.some((r) => r.status === "incoming");
  if (!changed) { try { changed = (await api("/api/review/head")).head !== S.head; } catch { return; } }
  if (changed) { if (!(await refresh(true))) return; } else S.loadedAt = Date.now();
  if (location.hash !== hs || document.querySelector(".dlg-bg")) return;
  onAll ? renderAll() : renderList();
}, 60000);
/* This page lives beside the crew app. If the crew app's offline helper is active in this browser, keep its saved start page
   pointing at the crew app, not at this page. */
if (navigator.serviceWorker && navigator.serviceWorker.controller && window.caches) {
  const key = new URL("../", location.href).pathname;
  fetch(key, { cache: "no-store" }).then((res) => (res.ok ? caches.keys().then((ks) => Promise.all(ks.filter((k) => k === "snowlog-apps-v2").map((k) => caches.open(k).then((c) => c.put(key, res.clone()))))) : null)).catch(() => {});
}
render();
