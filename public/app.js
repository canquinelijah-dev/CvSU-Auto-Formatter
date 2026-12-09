/* app.js (progress 7+) - ties the page together: templates, file reading, live preview, formatting, download. */
"use strict";
const $ = (id) => document.getElementById(id);
const MAX_SIZE_MB = 10;
const OPT_IDS = ["logoOn", "paperSize", "marginTop", "marginBottom", "marginLeft", "marginRight", "pageNumbers", "headerMode", "fontFamily", "fontSize", "lineSpacing", "afterPt", "textAlign", "indent", "headings", "citationStyle"];
const META_IDS = ["college", "course", "subject", "section", "paperTitle", "studentName", "studentNo", "activityNo", "docDate", "coverOn"];
const PRIVATE_IDS = ["studentName", "studentNo"]; // never kept in the browser after a reload

const form = $("formatterForm"), fileInput = $("docx"), submitBtn = $("submitBtn"), messageEl = $("message");
const downloadSection = $("downloadSection"), downloadLink = $("downloadLink"), downloadMeta = $("downloadMeta");
const state = { types: [".docx", ".pdf", ".txt", ".md", ".odt"], typeId: null, tplId: null, tplOpts: null, file: null, items: null, readToken: 0 };

/* ---------- small helpers ---------- */
const formatSize = (b) => (b < 1048576 ? (b / 1024).toFixed(0) + " KB" : (b / 1048576).toFixed(1) + " MB");
const extOf = (name) => "." + String(name).split(".").pop().toLowerCase();
function showMessage(text, isError = false) {
    messageEl.textContent = text;
    messageEl.className = "message" + (text ? (isError ? " error" : " ok") : "");
}
const el = (tag, cls, text) => { const n = document.createElement(tag); if (cls) n.className = cls; if (text != null) n.textContent = text; return n; };
const num = (id, d) => { const v = parseFloat($(id).value); return Number.isFinite(v) ? v : d; };

/* ---------- reading / writing the option fields ---------- */
function readOptions() {
    return {
        paper: $("paperSize").value, font: $("fontFamily").value, size: num("fontSize", 12), spacing: num("lineSpacing", 2),
        after: num("afterPt", 0), indent: Number($("indent").value), align: $("textAlign").value, headings: $("headings").value,
        pageNumbers: $("pageNumbers").value, citation: $("citationStyle").value, header: $("logoOn").checked ? $("headerMode").value : "none", // logo toggle: ON by default
        margins: { top: num("marginTop", 1), bottom: num("marginBottom", 1), left: num("marginLeft", 1), right: num("marginRight", 1) }
    };
}
function applyOptions(o) {
    $("paperSize").value = o.paper; $("fontFamily").value = o.font; $("fontSize").value = o.size;
    $("lineSpacing").value = String(o.spacing); $("afterPt").value = o.after; $("indent").value = String(o.indent);
    $("textAlign").value = o.align; $("headings").value = o.headings; $("pageNumbers").value = o.pageNumbers;
    $("citationStyle").value = o.citation;
    $("logoOn").checked = true;                                   // every template starts with the logo ON (the student can switch it off)
    $("headerMode").value = o.header === "all" ? "all" : "first"; syncLogo();
    $("marginTop").value = o.margins.top; $("marginBottom").value = o.margins.bottom;
    $("marginLeft").value = o.margins.left; $("marginRight").value = o.margins.right;
    // keep select boxes valid even if a template used a value that has no option (e.g. spacing 1.15)
    if ($("lineSpacing").value !== String(o.spacing)) { const op = el("option", "", String(o.spacing)); op.value = String(o.spacing); $("lineSpacing").appendChild(op); $("lineSpacing").value = String(o.spacing); }
}
const typeLabel = () => { const t = CvsuTemplates.TYPES.find((x) => x.id === state.typeId); return t ? t.label : ""; };
const prettyDate = (v) => { if (!v) return ""; const d = new Date(v + "T00:00:00"); return isNaN(d) ? "" : d.toLocaleDateString("en-US", { year: "numeric", month: "long", day: "numeric" }); };
function readCover() {
    if (!$("coverOn").checked) return null;
    return {
        on: true, college: CvsuTemplates.collegeName($("college").value), docType: typeLabel(), title: $("paperTitle").value,
        course: $("course").value, subject: $("subject").value, year: $("section").value, section: "",
        name: $("studentName").value, number: $("studentNo").value, activity: $("activityNo").value, date: prettyDate($("docDate").value)
    };
}
const fullOptions = () => DocxFormatter.sanitize({ ...readOptions(), cover: readCover() });
function marginsValid() {
    return ["marginTop", "marginBottom", "marginLeft", "marginRight"].every((id) => { const v = parseFloat($(id).value); return v >= 0.5 && v <= 3; });
}

/* ---------- document types and templates ---------- */
function renderTypes() {
    const grid = $("typeGrid");
    CvsuTemplates.TYPES.forEach((t) => {
        const label = el("label", "card type-card");
        const input = el("input", "sr-only");
        input.type = "radio"; input.name = "docType"; input.value = t.id;
        label.append(input, el("span", "badge", t.badge), el("span", "card-title", t.label), el("span", "card-sub", t.desc), el("span", "tick"));
        grid.appendChild(label);
        input.addEventListener("change", () => selectType(t.id));
    });
}
function renderTemplates(typeId) {
    const grid = $("tplGrid");
    grid.replaceChildren();
    const type = CvsuTemplates.TYPES.find((t) => t.id === typeId);
    $("tplHint").classList.toggle("hidden", !!type);
    if (!type) return;
    type.templates.forEach((t) => {
        const label = el("label", "card tpl-card");
        const input = el("input", "sr-only");
        input.type = "radio"; input.name = "template"; input.value = t.id;
        const body = el("span", "tpl-body");
        body.append(el("span", "card-title", t.name), el("span", "card-sub", t.blurb));
        const chips = el("span", "mini");
        CvsuTemplates.summary(DocxFormatter.sanitize(t.opts)).slice(1, 4).forEach((c) => chips.appendChild(el("span", "mini-chip", c)));
        body.appendChild(chips);
        label.append(input, Preview.thumb(DocxFormatter.sanitize(t.opts)), body, el("span", "tick"));
        grid.appendChild(label);
        input.addEventListener("change", () => selectTemplate(t));
    });
}
function selectType(typeId) {
    state.typeId = typeId; state.tplId = null; state.tplOpts = null;
    renderTemplates(typeId);
    updateSummary(); markSteps(); refreshPreview(true);
    const first = $("tplGrid").querySelector("input");
    if (first && window.matchMedia("(min-width: 900px)").matches === false) $("step2").scrollIntoView({ behavior: "smooth", block: "start" });
}
function selectTemplate(t, quiet) {
    state.tplId = t.id;
    state.tplOpts = DocxFormatter.sanitize(t.opts);
    applyOptions(t.opts);
    updateSummary(); markSteps(); refreshPreview(true);
    if (!quiet) showMessage(`“${t.name}” loaded. You can still change any setting under “Customize”.`);
}
const currentTemplate = () => CvsuTemplates.find(state.typeId, state.tplId);

function isCustomized() {
    if (!state.tplOpts) return false;
    const now = DocxFormatter.sanitize(readOptions());
    now.cover = null;
    const base = { ...state.tplOpts, cover: null };
    return JSON.stringify(now) !== JSON.stringify(base);
}
function updateSummary() {
    const chips = $("summaryChips");
    chips.replaceChildren();
    if (!state.tplId) { chips.appendChild(el("span", "chip muted", "Pick a type and a template to see its settings")); $("customBadge").classList.add("hidden"); return; }
    CvsuTemplates.summary(DocxFormatter.sanitize(readOptions())).forEach((c) => chips.appendChild(el("span", "chip", c)));
    $("customBadge").classList.toggle("hidden", !isCustomized());
    $("resetTemplate").disabled = !isCustomized();
}
function markSteps() {
    $("step1").classList.toggle("done", !!state.typeId);
    $("step2").classList.toggle("done", !!state.tplId);
    $("step3").classList.toggle("done", !!state.file && !!state.items);
}

/* ---------- the live preview ---------- */
function refreshPreview(immediate) {
    const tpl = currentTemplate();
    const opts = fullOptions();
    Preview.update({
        items: state.items, opts, label: tpl ? tpl.name : (state.tplId === null ? "" : "Custom"),
        onInfo: (i) => { $("pvPages").textContent = `${i.afterPages} page(s) after · ${i.beforePages} before`; }
    }, immediate);
    const src = $("pvSource");
    if (state.reading) src.textContent = "Reading your file…";
    else if (state.items && state.file) src.textContent = `Showing your file: ${state.file.name} (${state.items.length} paragraphs)`;
    else src.textContent = "Showing sample text. Upload a file to see your own paper here.";
}
const syncLogo = () => { $("headerMode").disabled = !$("logoOn").checked; };
function onChange() { syncLogo(); updateSummary(); refreshPreview(false); }

/* ---------- reading the uploaded file (for the preview) ---------- */
function checkFile(file) {
    const ext = extOf(file.name);
    if (!state.types.includes(ext)) return `This file type is not supported. Accepted: ${state.types.join(", ")}.`;
    if (file.size > MAX_SIZE_MB * 1048576) return `File is too large. Maximum size is ${MAX_SIZE_MB} MB.`;
    if (file.size === 0) return "This file is empty.";
    return "";
}
const toItems = (paras) => paras.map((p) => ({ text: p.text, heading: p.heading !== undefined ? !!p.heading : p.level > 0 })).filter((p) => p.text);

async function previewFromServer(file) {
    const res = await fetch("/api/extract?" + new URLSearchParams({ n: file.name }), {
        method: "POST", headers: { "Content-Type": "application/octet-stream", "X-Requested-With": "cvsu-formatter" },
        body: file, cache: "no-store", credentials: "same-origin"
    });
    const body = await res.json().catch(() => ({}));
    if (!res.ok) throw new Error(body.error || "Could not read this file.");
    return toItems(body.paras || []);
}
async function readPreviewItems(file) {
    const ext = extOf(file.name);
    if (ext === ".txt" || ext === ".md") {                       // plain text is read right here in the browser
        const bytes = new Uint8Array(await file.arrayBuffer());
        if (bytes.includes(0)) throw new Error("This file type is not supported.");
        return toItems(TextParse.textToParas(TextParse.decode(bytes), ext === ".md")).slice(0, 400);
    }
    if (ext === ".docx" && window.JSZip) {                       // .docx is read here too: nothing is uploaded for the preview
        try { return toItems(await DocxFormatter.extractText(await file.arrayBuffer(), DocxFormatter.browserDeps())); }
        catch (e) { /* fall through: the server gives a clearer error */ }
    }
    return previewFromServer(file);                              // PDF / ODT / DOC / RTF are read by the server (text only, nothing is stored)
}
async function loadFile(file) {
    const my = ++state.readToken;
    state.file = file; state.items = null; state.reading = false;
    showMessage("");
    $("drop").classList.toggle("has-file", !!file);
    if (!file) { $("fileInfo").textContent = "No file selected."; markSteps(); return refreshPreview(true); }
    $("fileInfo").textContent = `Selected: ${file.name} (${formatSize(file.size)})`;
    const problem = checkFile(file);
    if (problem) { state.file = null; $("drop").classList.remove("has-file"); showMessage(problem, true); markSteps(); return refreshPreview(true); }
    state.reading = true; refreshPreview(true);
    try {
        const items = await readPreviewItems(file);
        if (my !== state.readToken) return;
        state.items = items.length ? items : null;
        if (!items.length) showMessage("No text was found in this file, so the preview shows the sample.", true);
    } catch (err) {
        if (my !== state.readToken) return;
        showMessage(err.message || "Could not read this file.", true);
    }
    state.reading = false;
    markSteps(); refreshPreview(true);
}

/* ---------- formatting on the server ---------- */
async function produce(file, opts) {
    const q = new URLSearchParams({ o: JSON.stringify(opts), n: file.name });
    const res = await fetch(`/api/format?${q}`, {
        method: "POST", headers: { "Content-Type": "application/octet-stream", "X-Requested-With": "cvsu-formatter" },
        body: file, cache: "no-store", credentials: "same-origin"
    });
    const body = await res.json().catch(() => ({}));
    if (!res.ok) throw new Error(body.error || "The server could not format this file.");
    return body;
}

/* ---------- result + countdown (see retention.js) ---------- */
const countdownText = $("countdownText"), countdownBar = $("countdownBar"), autoDownload = $("autoDownload");
const snapshot = () => {
    const f = {};
    [...OPT_IDS, ...META_IDS].filter((id) => !PRIVATE_IDS.includes(id)).forEach((id) => { f[id] = $(id).type === "checkbox" ? $(id).checked : $(id).value; });
    return { fields: f, typeId: state.typeId, tplId: state.tplId };
};
const clock = (ms) => { const t = Math.ceil(ms / 1000), p = (n) => String(n).padStart(2, "0"); return `${Math.floor(t / 3600)}:${p(Math.floor((t % 3600) / 60))}:${p(t % 60)}`; };
try { autoDownload.checked = localStorage.getItem("cvsuAutoDownload") === "1"; } catch (e) {}
autoDownload.addEventListener("change", () => { try { localStorage.setItem("cvsuAutoDownload", autoDownload.checked ? "1" : "0"); } catch (e) {} });
$("deleteNow").addEventListener("click", () => Retention.remove("deleted"));

Retention.on({
    show(rec, href, fresh) {
        downloadLink.href = href;
        downloadLink.download = rec.name;
        downloadLink.textContent = `Download ${rec.name}`;
        downloadMeta.textContent = `${rec.stats.paragraphs} paragraphs formatted, ${rec.stats.headings || 0} headings, ${rec.stats.references} reference entries${rec.stats.header ? ", CvSU header added" : ""}${rec.stats.cover ? ", cover page added" : ""}.`;
        downloadSection.classList.remove("hidden");
        if (fresh) { downloadSection.scrollIntoView({ behavior: "smooth", block: "nearest" }); if (autoDownload.checked) downloadLink.click(); }
    },
    tick(left, total) {
        countdownText.textContent = `This file is erased in ${clock(left)}`;
        countdownBar.style.width = `${(left / total) * 100}%`;
    },
    restore(rec) { // the page was reloaded: bring the settings back (the paper's text is never stored)
        const f = rec.fields || {};
        if (rec.typeId) { const r = document.querySelector(`input[name=docType][value="${rec.typeId}"]`); if (r) { r.checked = true; state.typeId = rec.typeId; renderTemplates(rec.typeId); } }
        const t = CvsuTemplates.find(rec.typeId, rec.tplId);
        if (t) { const r = document.querySelector(`input[name=template][value="${rec.tplId}"]`); if (r) r.checked = true; state.tplId = t.id; state.tplOpts = DocxFormatter.sanitize(t.opts); }
        for (const id in f) { const n = $(id); if (!n) continue; if (n.type === "checkbox") n.checked = !!f[id]; else n.value = f[id]; }
        syncLogo(); updateSummary(); markSteps(); refreshPreview(true);
        showMessage("Welcome back. Your file is still available until the timer runs out.");
    },
    expire(reason) {
        downloadSection.classList.add("hidden");
        showMessage(reason === "expired" ? "Time is up. Your file was erased." : "Your file was erased.");
    }
});
const showResult = (r) => Retention.start({ id: r.id, token: r.deleteToken, name: r.name, stats: r.stats, expiresAt: r.expiresAt, serverTime: r.serverTime, ...snapshot() });

/* ---------- startup helpers ---------- */
async function loadCapabilities() {
    try {
        const c = await (await fetch("/api/capabilities", { cache: "no-store" })).json();
        if (Array.isArray(c.extensions) && c.extensions.length) {
            state.types = c.extensions;
            fileInput.accept = c.extensions.join(",");
            $("typesHint").textContent = `Accepted: ${c.extensions.join(", ")}. The result is always a Word (.docx) file.`;
        }
    } catch (e) {
        showMessage("The formatting server is not reachable. Start it with “npm start” and open http://localhost:3000 in your browser.", true);
    }
}

/* ---------- events ---------- */
fileInput.addEventListener("change", () => loadFile(fileInput.files[0] || null));

const drop = $("drop");
["dragenter", "dragover"].forEach((ev) => drop.addEventListener(ev, (e) => { e.preventDefault(); drop.classList.add("drag"); }));
["dragleave", "dragend"].forEach((ev) => drop.addEventListener(ev, () => drop.classList.remove("drag")));
drop.addEventListener("drop", (e) => {
    e.preventDefault(); drop.classList.remove("drag");
    const f = e.dataTransfer && e.dataTransfer.files && e.dataTransfer.files[0];
    if (!f) return;
    try { fileInput.files = e.dataTransfer.files; } catch (err) { /* older browsers: we keep the file in state.file anyway */ }
    loadFile(f);
});
// stop the browser from opening a file that is dropped outside the box
["dragover", "drop"].forEach((ev) => window.addEventListener(ev, (e) => { if (!e.target.closest || !e.target.closest("#drop")) e.preventDefault(); }));

[...OPT_IDS, ...META_IDS].forEach((id) => {
    const n = $(id);
    n.addEventListener(n.tagName === "INPUT" && (n.type === "text" || n.type === "number") ? "input" : "change", onChange);
});
$("resetTemplate").addEventListener("click", () => { const t = currentTemplate(); if (t) selectTemplate(t, true); showMessage("Settings reset to the template."); });

document.querySelectorAll("input[name=pvMode]").forEach((r) => r.addEventListener("change", () => Preview.setMode(r.value)));
const zoomLabel = $("zoomFit");
const setZoom = (z) => { zoomLabel.textContent = Math.round(Preview.setZoom(z) * 100) + "%"; };
let zoom = 1;
$("zoomIn").addEventListener("click", () => { zoom = Math.min(2, zoom + 0.25); setZoom(zoom); });
$("zoomOut").addEventListener("click", () => { zoom = Math.max(0.5, zoom - 0.25); setZoom(zoom); });
zoomLabel.addEventListener("click", () => { zoom = 1; setZoom(zoom); });
$("jumpPreview").addEventListener("click", () => $("previewPanel").scrollIntoView({ behavior: "smooth", block: "start" }));

form.addEventListener("reset", () => {
    Retention.remove("deleted");
    state.readToken++; state.file = null; state.items = null; state.typeId = null; state.tplId = null; state.tplOpts = null; state.reading = false;
    $("drop").classList.remove("has-file");
    $("fileInfo").textContent = "No file selected.";
    showMessage("");
    setTimeout(() => { renderTemplates(null); updateSummary(); markSteps(); refreshPreview(true); }, 0);
});

form.addEventListener("submit", async (event) => {
    event.preventDefault();
    const file = state.file;
    if (!state.typeId || !state.tplId) { $("step1").scrollIntoView({ behavior: "smooth", block: "start" }); return showMessage("Please choose a document type and a template first.", true); }
    if (!file) { $("step3").scrollIntoView({ behavior: "smooth", block: "center" }); return showMessage("Please choose a file to format.", true); }
    const problem = checkFile(file);
    if (problem) return showMessage(problem, true);
    if (!marginsValid()) { $("customPanel").open = true; return showMessage("Margins must be between 0.5 and 3 inches.", true); }

    submitBtn.disabled = true; submitBtn.classList.add("busy"); submitBtn.textContent = "Formatting…";
    showMessage("");
    try {
        const r = await produce(file, fullOptions());
        showResult(r);
        showMessage(r.converted
            ? `Done. Converted from ${r.source.toUpperCase()} to Word (text only: images and tables are not kept). Please check the result.`
            : "Done. Your paper is ready to download.");
    } catch (err) {
        showMessage(err.message || "Something went wrong while formatting.", true);
    } finally {
        submitBtn.disabled = false; submitBtn.classList.remove("busy"); submitBtn.textContent = "Format my paper";
    }
});

/* ---------- go ---------- */
(function init() {
    CvsuTemplates.COLLEGES.forEach(([code, name]) => { const o = el("option", "", `${code} - ${name}`); o.value = code; $("college").appendChild(o); });
    DocxFormatter.FONTS.forEach((f) => { const o = el("option", "", f); o.value = f; $("fontFamily").appendChild(o); });
    $("docDate").value = new Date().toISOString().slice(0, 10);
    renderTypes(); renderTemplates(null);
    Preview.init($("previewPanel"));
    updateSummary(); markSteps(); refreshPreview(true);
    loadCapabilities();
    Retention.restore();
})();
