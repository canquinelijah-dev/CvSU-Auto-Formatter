"use strict";
/* convert.js - turns other file types into a plain .docx so formatter.js can format them.
 *
 *   .docx   used as is
 *   .pdf    text is read with pdf.js and re-flowed into paragraphs (Node 22.13+; images/tables are not kept)
 *   .txt .md   read as text
 *   .odt    text read from content.xml
 *   .doc .rtf  only if LibreOffice is installed AND switched on (ENABLE_LIBREOFFICE=1)
 *
 * The file type is decided from the file's first bytes, never from its name.
 * The result is text only: that is what "formatting" needs, and it keeps the attack surface small. */
const fs = require("fs");
const os = require("os");
const path = require("path");
const { spawn } = require("child_process");

function fail(status, message) {
    const e = new Error(message);
    e.status = status;
    e.expose = true; // safe to show to the visitor
    return e;
}
const W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const TEXT_NS = "urn:oasis:names:tc:opendocument:xmlns:text:1.0";
const MAX_PARAS = 20000;
const MAX_CHARS = 5000000;

/* ---------- build a clean .docx from [{ text, level }] (level 0 = body, 1-3 = heading) ---------- */
const esc = (s) => s.replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F\uFFFE\uFFFF]/g, "").replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;");

async function buildDocx(paras, JSZip) {
    let chars = 0;
    const list = paras.filter((p) => p.text && p.text.trim()).slice(0, MAX_PARAS);
    for (const p of list) { chars += p.text.length; if (chars > MAX_CHARS) throw fail(422, "This file has too much text."); }
    if (!list.length) throw fail(422, "No text was found in this file.");
    const body = list.map((p) => {
        const pPr = p.level ? `<w:pPr><w:pStyle w:val="Heading${Math.min(p.level, 3)}"/></w:pPr>` : "";
        return `<w:p>${pPr}<w:r><w:t xml:space="preserve">${esc(p.text.trim())}</w:t></w:r></w:p>`;
    }).join("");
    const head = (n) => `<w:style w:type="paragraph" w:styleId="Heading${n}"><w:name w:val="heading ${n}"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:pPr><w:keepNext/><w:outlineLvl w:val="${n - 1}"/></w:pPr><w:rPr><w:b/><w:bCs/></w:rPr></w:style>`;
    const decl = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';
    const z = new JSZip();
    z.file("[Content_Types].xml", decl + '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/></Types>');
    z.file("_rels/.rels", decl + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>');
    z.file("word/_rels/document.xml.rels", decl + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>');
    z.file("word/styles.xml", decl + `<w:styles xmlns:w="${W}"><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>${head(1)}${head(2)}${head(3)}</w:styles>`);
    z.file("word/document.xml", decl + `<w:document xmlns:w="${W}"><w:body>${body}<w:sectPr/></w:body></w:document>`);
    return z.generateAsync({ type: "nodebuffer", compression: "DEFLATE" });
}

/* ---------- plain text and Markdown ---------- */
function decodeText(buf) {
    if (buf.includes(0)) throw fail(415, "This file type is not supported.");
    let s;
    try { s = new TextDecoder("utf-8", { fatal: true }).decode(buf); } catch (e) { s = new TextDecoder("windows-1252").decode(buf); }
    return s.replace(/^\uFEFF/, "").replace(/\r\n?/g, "\n");
}
const { textToParas } = require("./public/textparse.js"); // same parser the browser preview uses

/* ---------- ODT ---------- */
async function odtToParas(zip, parse, cfg) {
    const f = zip.file("content.xml");
    if (!f) throw fail(415, "This is not a valid OpenDocument text file.");
    const xml = await f.async("string");
    if (/<!DOCTYPE|<!ENTITY/i.test(xml)) throw fail(422, "This document contains unsupported content.");
    let doc;
    try { doc = parse(xml); } catch (e) { throw fail(415, "This is not a valid OpenDocument text file."); }
    const out = [];
    const textOf = (n) => {
        let s = "";
        for (let c = n.firstChild; c; c = c.nextSibling) {
            if (c.nodeType === 3) s += c.data;
            else if (c.nodeType === 1) {
                if (c.namespaceURI === TEXT_NS && (c.localName === "note" || c.localName === "annotation")) continue;
                if (c.namespaceURI === TEXT_NS && c.localName === "s") s += " ".repeat(Math.min(Number(c.getAttributeNS(TEXT_NS, "c")) || 1, 50));
                else if (c.namespaceURI === TEXT_NS && (c.localName === "tab" || c.localName === "line-break")) s += " ";
                else s += textOf(c);
            }
        }
        return s;
    };
    const walk = (n) => {
        for (let c = n.firstChild; c && out.length < MAX_PARAS; c = c.nextSibling) {
            if (c.nodeType !== 1) continue;
            if (c.namespaceURI === TEXT_NS && (c.localName === "p" || c.localName === "h")) {
                const t = textOf(c).replace(/\s+/g, " ").trim();
                const styled = /^(?:Heading|Title)[_ 0-9x]*?(\d)?$/i.exec((c.getAttributeNS(TEXT_NS, "style-name") || "").replace(/_20_/g, " "));
                const level = c.localName === "h" ? Math.min(Number(c.getAttributeNS(TEXT_NS, "outline-level")) || 1, 3) : styled ? Math.min(Number(styled[1]) || 1, 3) : 0;
                if (t) out.push({ text: t, level });
            } else walk(c);
        }
    };
    walk(doc.documentElement);
    return out;
}

/* ---------- PDF (text only) ---------- */
let pdfjsPromise;
const loadPdfjs = () => (pdfjsPromise = pdfjsPromise || import("pdfjs-dist/legacy/build/pdf.mjs"));
const median = (a) => { if (!a.length) return 0; const s = [...a].sort((x, y) => x - y); return s[Math.floor(s.length / 2)]; };

function pageLines(items, pageH, pageIdx) {
    const rows = [];
    for (const it of items) {
        if (typeof it.str !== "string" || !it.str) continue;
        const x = it.transform[4], y = it.transform[5], size = Math.abs(it.transform[3]) || it.height || 10;
        let row = null;
        for (let i = rows.length - 1; i >= Math.max(0, rows.length - 8); i--) if (Math.abs(rows[i].y - y) <= size * 0.4) { row = rows[i]; break; }
        if (!row) { row = { y, size: 0, items: [] }; rows.push(row); }
        row.items.push({ x, w: it.width || 0, s: it.str });
        row.size = Math.max(row.size, size);
    }
    rows.sort((a, b) => b.y - a.y);
    const lines = [];
    for (const r of rows) {
        r.items.sort((a, b) => a.x - b.x);
        let text = "", end = null;
        for (const it of r.items) {
            if (end !== null && !/\s$/.test(text) && !/^\s/.test(it.s) && it.x - end > r.size * 0.2) text += " ";
            text += it.s;
            end = it.x + it.w;
        }
        text = text.replace(/\s+/g, " ").trim();
        if (!text) continue;
        const edge = r.y < pageH * 0.08 || r.y > pageH * 0.92;
        if (edge && /^(page\s+)?\d{1,4}(\s*(of|\/)\s*\d{1,4})?$/i.test(text)) continue; // page numbers
        const last = r.items[r.items.length - 1];
        lines.push({ text, y: r.y, size: r.size, x0: r.items[0].x, x1: last.x + last.w, page: pageIdx });
    }
    return lines;
}

function reflow(lines) {
    const long = lines.filter((l) => l.text.length > 40).map((l) => l.size);
    const body = median(long.length ? long : lines.map((l) => l.size)) || 10;
    const gaps = [];
    for (let i = 1; i < lines.length; i++) {
        const g = lines[i - 1].y - lines[i].y;
        if (lines[i - 1].page === lines[i].page && g > 0 && g < body * 3) gaps.push(g);
    }
    const lineGap = median(gaps) || body * 1.2;
    const margin = {}, rightEdges = {}, right = {};
    for (const l of lines) if (l.text.length > 30) {
        margin[l.page] = Math.min(margin[l.page] === undefined ? Infinity : margin[l.page], l.x0);
        (rightEdges[l.page] = rightEdges[l.page] || []).push(l.x1);
    }
    for (const p in rightEdges) { const a = rightEdges[p].sort((x, y) => x - y); right[p] = a[Math.floor(a.length * 0.85)]; } // where full lines usually end

    const out = [];
    let cur = null, prev = null, afterHeading = false;
    const flush = () => { if (cur) out.push(cur); cur = null; };
    for (const l of lines) {
        const named = l.text.length <= 60 && !/[.,;:]$/.test(l.text) && /^(chapter\s+[\w.]+|abstract|introduction|references|bibliography|works cited|conclusions?|recommendations?|acknowledg\w+|appendix\b)/i.test(l.text);
        const caps = l.text.length >= 3 && l.text.length <= 80 && /[A-Z]/.test(l.text) && l.text === l.text.toUpperCase() && !/[.,;:]$/.test(l.text);
        if (l.size >= body * 1.15 || caps || named) {
            flush();
            out.push({ text: l.text, level: l.size >= body * 1.4 ? 1 : 2 });
            afterHeading = true; prev = l;
            continue;
        }
        const gap = prev && prev.page === l.page ? prev.y - l.y : 0;
        const indented = l.x0 - (margin[l.page] || 0) > body * 1.2;
        // the last line of a paragraph usually stops well before the right edge and ends a sentence
        const endsShort = prev && prev.page === l.page && right[prev.page] && (prev.x1 - (margin[prev.page] || 0)) < 0.75 * (right[prev.page] - (margin[prev.page] || 0)) && /[.!?:"\u201d)]$/.test(prev.text);
        if (!cur || afterHeading || gap > lineGap * 1.25 || endsShort || (indented && /[.!?:"\u201d)]$/.test(cur.text))) {
            flush();
            cur = { text: l.text, level: 0 };
        } else if (/[A-Za-z]-$/.test(cur.text) && /^[a-z]/.test(l.text)) cur.text = cur.text.slice(0, -1) + l.text;
        else cur.text += " " + l.text;
        afterHeading = false; prev = l;
    }
    flush();
    return out;
}

async function pdfToParas(buf, cfg) {
    const pdfjs = await loadPdfjs();
    let doc, task;
    try {
        task = pdfjs.getDocument({
            data: new Uint8Array(buf), isEvalSupported: false, disableFontFace: true, useSystemFonts: false,
            useWorkerFetch: false, enableXfa: false, verbosity: 0
        });
        doc = await task.promise;
    } catch (e) {
        throw fail(e && e.name === "PasswordException" ? 422 : 415, e && e.name === "PasswordException" ? "This PDF is password-protected." : "This PDF could not be read.");
    }
    try {
        if (doc.numPages > cfg.maxPdfPages) throw fail(422, `This PDF has too many pages (limit ${cfg.maxPdfPages}).`);
        let lines = [];
        for (let n = 1; n <= doc.numPages; n++) {
            const page = await doc.getPage(n);
            const h = page.getViewport({ scale: 1 }).height;
            lines = lines.concat(pageLines((await page.getTextContent()).items, h, n));
            page.cleanup();
        }
        const paras = reflow(lines);
        if (paras.reduce((n, p) => n + p.text.length, 0) < 20) throw fail(422, "This PDF has no selectable text. Scanned PDFs need OCR, which is not supported.");
        return paras;
    } finally {
        try { Promise.resolve(task.destroy()).catch(() => {}); } catch (e) { /* already closed */ }
    }
}

/* ---------- .doc / .rtf through LibreOffice (optional, off by default) ---------- */
async function officeToDocx(buf, ext, cfg) {
    const dir = await fs.promises.mkdtemp(path.join(os.tmpdir(), "cvsu-")); // private folder (mode 0700)
    try {
        const input = path.join(dir, "input." + ext);
        await fs.promises.writeFile(input, buf, { mode: 0o600 });
        const args = ["--headless", "--norestore", "--nolockcheck", "--nodefault", "--nologo", `-env:UserInstallation=file://${dir}/profile`,
            "--convert-to", "docx:MS Word 2007 XML", "--outdir", dir, input];
        await new Promise((resolve, reject) => {
            const child = spawn(cfg.soffice, args, { detached: true, stdio: "ignore", env: { PATH: "/usr/bin:/bin", HOME: dir } });
            const timer = setTimeout(() => { try { process.kill(-child.pid, "SIGKILL"); } catch (e) {} }, cfg.officeTimeoutMs);
            child.on("error", (e) => { clearTimeout(timer); reject(e); });
            child.on("exit", () => { clearTimeout(timer); try { process.kill(-child.pid, "SIGKILL"); } catch (e) {} resolve(); });
        });
        try { return await fs.promises.readFile(path.join(dir, "input.docx")); } catch (e) { throw fail(422, "This file could not be converted."); }
    } finally {
        await fs.promises.rm(dir, { recursive: true, force: true }); // erased right away
    }
}

/* ---------- the public part ---------- */
function createConverter({ JSZip, parse }, options) {
    const cfg = { maxPdfPages: 150, soffice: null, officeTimeoutMs: 40000, maxZipEntries: 3000, ...options };
    if (cfg.soffice && !fs.existsSync(cfg.soffice)) cfg.soffice = null;
    let pdfOk = false;

    async function probe() {
        try { await loadPdfjs(); pdfOk = true; } catch (e) { pdfOk = false; }
        return { pdf: pdfOk, office: !!cfg.soffice };
    }
    const extensions = () => [".docx", ...(pdfOk ? [".pdf"] : []), ".txt", ".md", ".odt", ...(cfg.soffice ? [".rtf", ".doc"] : [])];

    async function toDocx(buf, name) {
        const head = buf.toString("latin1", 0, 8);
        const wrap = async (paras, source) => ({ docx: await buildDocx(paras, JSZip), source, converted: true });

        if (head.startsWith("%PDF-")) {
            if (!pdfOk) throw fail(501, "PDF files are not supported on this server.");
            return wrap(await pdfToParas(buf, cfg), "pdf");
        }
        if (buf[0] === 0x50 && buf[1] === 0x4b && buf[2] === 0x03 && buf[3] === 0x04) {
            let zip;
            try { zip = await JSZip.loadAsync(buf); } catch (e) { throw fail(415, "This file could not be read."); }
            if (Object.keys(zip.files).length > cfg.maxZipEntries) throw fail(422, "This document has too many parts.");
            if (zip.file("word/document.xml")) return { docx: buf, source: "docx", converted: false };
            const mt = zip.file("mimetype");
            if (mt && (await mt.async("string")).trim() === "application/vnd.oasis.opendocument.text") return wrap(await odtToParas(zip, parse, cfg), "odt");
            throw fail(415, "This file type is not supported. Please upload Word, PDF, ODT or text files.");
        }
        if (buf.subarray(0, 8).equals(Buffer.from([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1]))) {
            if (!buf.includes(Buffer.from("WordDocument", "utf16le"))) throw fail(415, "This file type is not supported.");
            if (!cfg.soffice) throw fail(501, "Old .doc files are not supported on this server. Please save the file as .docx and upload that.");
            return wrap(await parseOffice(buf, "doc"), "doc");
        }
        if (head.startsWith("{\\rtf")) {
            if (!cfg.soffice) throw fail(501, "RTF files are not supported on this server. Please save the file as .docx and upload that.");
            return wrap(await parseOffice(buf, "rtf"), "rtf");
        }
        const text = decodeText(buf);
        return wrap(textToParas(text, /\.(md|markdown)$/i.test(String(name || ""))), /\.(md|markdown)$/i.test(String(name || "")) ? "md" : "txt");
    }
    // LibreOffice gives back a real .docx; read its text so every converted file gets the same clean structure
    async function parseOffice(buf, ext) {
        const out = await officeToDocx(buf, ext, cfg);
        const zip = await JSZip.loadAsync(out);
        const f = zip.file("word/document.xml");
        if (!f) throw fail(422, "This file could not be converted.");
        const xml = await f.async("string");
        if (/<!DOCTYPE|<!ENTITY/i.test(xml)) throw fail(422, "This document contains unsupported content.");
        const doc = parse(xml), paras = [];
        for (const p of Array.from(doc.getElementsByTagNameNS(W, "p"))) {
            const t = Array.from(p.getElementsByTagNameNS(W, "t")).map((n) => n.textContent).join("").trim();
            const st = p.getElementsByTagNameNS(W, "pStyle")[0];
            const m = st && /^(?:Heading|heading)\s?(\d)/.exec(st.getAttributeNS(W, "val") || "");
            if (t) paras.push({ text: t, level: m ? Math.min(Number(m[1]), 3) : 0 });
        }
        return paras;
    }
    return { toDocx, extensions, probe };
}

module.exports = { createConverter, buildDocx, textToParas, fail };
