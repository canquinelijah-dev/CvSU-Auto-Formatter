/* formatter.js  (progress 7+)
 * The "auto-formatter" engine. A .docx is a zip file; the text lives in word/document.xml.
 * This file edits that XML: font, size, spacing, alignment, indent, margins, headings, page numbers,
 * the CvSU header image, an optional cover page, and reference hanging indents.
 * It never touches the network and never uses eval. Libraries are passed in as "deps".
 * Both the server (Node) and the browser preview use sanitize() and coverLines() from here,
 * so the preview and the real file are built from the same rules.
 */
(function (root, factory) {
    if (typeof module === "object" && module.exports) module.exports = factory(require("./textparse.js"));
    else root.DocxFormatter = factory(root.TextParse);
})(typeof self !== "undefined" ? self : this, function (TextParse) {
    "use strict";

    const W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    const R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    const WP_NS = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing";
    const A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main";
    const PIC_NS = "http://schemas.openxmlformats.org/drawingml/2006/picture";
    const DOCX_MIME = "application/vnd.openxmlformats-officedocument.wordprocessingml.document";
    const PAPER = { short: [12240, 15840], a4: [11906, 16838], long: [12240, 18720] }; // twips (1 in = 1440)
    const FONTS = ["Times New Roman", "Arial", "Calibri", "Cambria", "Georgia", "Garamond", "Book Antiqua", "Century Gothic", "Tahoma", "Verdana", "Courier New"];
    const PAGE_NUMS = ["none", "bottom-center", "bottom-right", "top-right"];
    const CITATIONS = ["none", "apa", "mla", "chicago", "ieee"];
    const HEADINGS = ["left", "center", "center-caps"];
    const HEADERS = ["none", "first", "all"];
    const ALIGNS = { left: "left", center: "center", right: "right", justify: "both" };
    const REF_HEADING = /^(references|bibliography|works cited|literature cited)$/i;
    const HEADING_STYLE = /^(title|subtitle|heading\d*)$/i;
    const COVER_FIELDS = ["college", "docType", "title", "course", "subject", "year", "section", "name", "number", "activity", "date"];

    // Word wants child elements in a fixed order, or it may call the file corrupt.
    const P_ORDER = ["pStyle","keepNext","keepLines","pageBreakBefore","framePr","widowControl","numPr","suppressLineNumbers","pBdr","shd","tabs","suppressAutoHyphens","kinsoku","wordWrap","overflowPunct","topLinePunct","autoSpaceDE","autoSpaceDN","bidi","adjustRightInd","snapToGrid","spacing","ind","contextualSpacing","mirrorIndents","suppressOverlap","jc","textDirection","textAlignment","textboxTightWrap","outlineLvl","divId","cnfStyle","rPr","sectPr","pPrChange"];
    const R_ORDER = ["rStyle","rFonts","b","bCs","i","iCs","caps","smallCaps","strike","dstrike","outline","shadow","emboss","imprint","noProof","snapToGrid","vanish","webHidden","color","spacing","w","kern","position","sz","szCs","highlight","u","effect","bdr","shd","fitText","vertAlign","rtl","cs","em","lang","eastAsianLayout","specVanish","oMath"];
    const S_ORDER = ["headerReference","footerReference","footnotePr","endnotePr","type","pgSz","pgMar","paperSrc","pgBorders","lnNumType","pgNumType","cols","formProt","vAlign","noEndnote","titlePg","textDirection","bidi","rtlGutter","docGrid","printerSettings","sectPrChange"];

    /* ---------- options: always clean them, never trust the caller ---------- */
    const cleanStr = (v, max) => String(v == null ? "" : v).replace(/[\u0000-\u001F\u007F\uFFFE\uFFFF]/g, " ").replace(/\s+/g, " ").trim().slice(0, max || 120);

    function sanitizeCover(c) {
        if (!c || c.on !== true) return null;
        const out = { on: true };
        COVER_FIELDS.forEach((k) => { out[k] = cleanStr(c[k]); });
        return out;
    }

    function sanitize(o) {
        o = o || {};
        const m = o.margins || {};
        const num = (v, min, max, d) => {
            v = Number(v);
            return Number.isFinite(v) ? Math.min(max, Math.max(min, v)) : d;
        };
        const pick = (v, list, d) => (list.includes(v) ? v : d);
        const r1 = (v) => Math.round(v * 20) / 20;
        const spacing = r1(num(o.spacing, 1, 3, 2));
        return {
            paper: pick(o.paper, Object.keys(PAPER), "short"),
            font: pick(o.font, FONTS, "Times New Roman"),
            size: r1(num(o.size, 8, 20, 12)),
            spacing,
            after: Math.round(num(o.after, 0, 24, spacing >= 2 ? 0 : 6)),   // points of space after each paragraph
            indent: r1(num(o.indent, 0, 1, 0)),                              // first-line indent in inches
            align: pick(o.align, Object.keys(ALIGNS), "left"),
            headings: pick(o.headings, HEADINGS, "left"),
            pageNumbers: pick(o.pageNumbers, PAGE_NUMS, "bottom-center"),
            header: pick(o.header, HEADERS, "none"),                         // CvSU header picture
            citation: pick(o.citation, CITATIONS, "none"),
            margins: {
                top: r1(num(m.top, 0.5, 3, 1)),
                bottom: r1(num(m.bottom, 0.5, 3, 1)),
                left: r1(num(m.left, 0.5, 3, 1)),
                right: r1(num(m.right, 0.5, 3, 1))
            },
            cover: sanitizeCover(o.cover)
        };
    }

    /* ---------- the cover page text: one list used by the Word file AND the preview ---------- */
    function coverLines(c) {
        if (!c || !c.on) return [];
        const L = [];
        const add = (t, bold, before) => { if (t) L.push({ t, b: !!bold, before: before || 0 }); };
        add(c.college, true, 1000);
        add(c.title && c.title.toUpperCase(), true, 2200);
        add(c.docType, false, 300);
        add([c.course, c.subject].filter(Boolean).join(" - "), false, 1600);
        add([c.year, c.section].filter(Boolean).join(" "), false, 0);
        add(c.activity, false, 0);
        if (c.name || c.number) add("Submitted by:", false, 1600);
        add(c.name, true, 120);
        add(c.number, false, 0);
        add(c.date, false, 700);
        return L;
    }

    /* ---------- small XML helpers ---------- */
    const isEl = (n) => n.nodeType === 1;
    const kids = (el, name) => Array.from(el.childNodes).filter((n) => isEl(n) && n.localName === name && n.namespaceURI === W);
    const child = (el, name) => kids(el, name)[0] || null;
    const setAttrs = (el, attrs) => { for (const k in attrs) el.setAttributeNS(W, "w:" + k, String(attrs[k])); };
    const dropAttr = (el, name) => { if (el.hasAttributeNS(W, name)) el.removeAttributeNS(W, name); };
    const twips = (inches) => Math.round(inches * 1440);
    const esc = (s) => String(s).replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");

    function ensure(parent, name, order) {
        let el = child(parent, name);
        if (!el) {
            el = parent.ownerDocument.createElementNS(W, "w:" + name);
            const idx = order.indexOf(name);
            const next = Array.from(parent.childNodes).find((n) => isEl(n) && order.indexOf(n.localName) > idx);
            parent.insertBefore(el, next || null);
        }
        return el;
    }
    function firstChildEnsure(parent, name) {
        let el = child(parent, name);
        if (!el) {
            el = parent.ownerDocument.createElementNS(W, "w:" + name);
            parent.insertBefore(el, parent.firstChild);
        }
        return el;
    }
    const textOf = (p) => Array.from(p.getElementsByTagNameNS(W, "t")).map((t) => t.textContent).join("");
    function isHeadingStyle(p) {
        const pPr = child(p, "pPr");
        const style = pPr && child(pPr, "pStyle");
        return !!style && HEADING_STYLE.test(style.getAttributeNS(W, "val") || "");
    }
    const hasNumbering = (p) => { const pPr = child(p, "pPr"); return !!(pPr && child(pPr, "numPr")); };
    function inTable(p) {
        for (let n = p.parentNode; n; n = n.parentNode) if (n.localName === "tc") return true;
        return false;
    }
    // heading = real Word heading style, or a short line that reads like one ("CHAPTER 1", "Introduction"...)
    function isHeading(p, text) {
        if (isHeadingStyle(p)) return true;
        return !!text && !hasNumbering(p) && TextParse.looksLikeHeading(text);
    }

    /* ---------- header / footer parts ---------- */
    const rprXml = (o, bold) => {
        const hs = Math.round(o.size * 2);
        return `<w:rPr><w:rFonts w:ascii="${o.font}" w:hAnsi="${o.font}" w:cs="${o.font}"/>${bold ? "<w:b/>" : ""}<w:sz w:val="${hs}"/><w:szCs w:val="${hs}"/></w:rPr>`;
    };
    function pageNumberPara(align, o) {
        const run = (inner) => `<w:r>${rprXml(o)}${inner}</w:r>`;
        return `<w:p><w:pPr><w:jc w:val="${align}"/></w:pPr>` +
            run('<w:fldChar w:fldCharType="begin"/>') + run('<w:instrText xml:space="preserve"> PAGE </w:instrText>') +
            run('<w:fldChar w:fldCharType="separate"/>') + run("<w:t>1</w:t>") + run('<w:fldChar w:fldCharType="end"/>') + "</w:p>";
    }
    function imagePara(rid, cx, cy) {
        return `<w:p><w:pPr><w:spacing w:before="0" w:after="120"/><w:jc w:val="center"/></w:pPr><w:r><w:drawing>` +
            `<wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="${cx}" cy="${cy}"/><wp:docPr id="1" name="CvSU header" descr="Cavite State University header"/>` +
            `<wp:cNvGraphicFramePr><a:graphicFrameLocks xmlns:a="${A_NS}" noChangeAspect="1"/></wp:cNvGraphicFramePr>` +
            `<a:graphic xmlns:a="${A_NS}"><a:graphicData uri="${PIC_NS}"><pic:pic xmlns:pic="${PIC_NS}">` +
            `<pic:nvPicPr><pic:cNvPr id="0" name="cvsu-header.png"/><pic:cNvPicPr/></pic:nvPicPr>` +
            `<pic:blipFill><a:blip r:embed="${rid}"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>` +
            `<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr>` +
            `</pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>`;
    }
    const partXml = (tag, inner) => `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<w:${tag} xmlns:w="${W}" xmlns:r="${R_NS}" xmlns:wp="${WP_NS}">${inner}</w:${tag}>`;

    function coverXml(lines, o) {
        const paras = lines.map((l) =>
            `<w:p><w:pPr><w:spacing w:before="${l.before}" w:after="0" w:line="360" w:lineRule="auto"/><w:jc w:val="center"/></w:pPr>` +
            `<w:r>${rprXml(o, l.b)}<w:t xml:space="preserve">${esc(l.t)}</w:t></w:r></w:p>`).join("");
        return paras + '<w:p><w:r><w:br w:type="page"/></w:r></w:p>';
    }

    async function readText(zip, path) {
        const f = zip.file(path);
        return f ? f.async("string") : null;
    }

    /* ---------- the main job ---------- */
    async function format(data, rawOpts, deps) {
        const o = sanitize(rawOpts);
        const zip = await deps.JSZip.loadAsync(data);
        const xml = await readText(zip, "word/document.xml");
        if (!xml) throw new Error("This does not look like a Word (.docx) file.");
        if (/<!DOCTYPE|<!ENTITY/i.test(xml)) throw new Error("This document contains unsupported content.");
        const doc = deps.parse(xml);
        const body = doc.getElementsByTagNameNS(W, "body")[0];
        if (!body) throw new Error("This document has no body to format.");

        const stats = { paragraphs: 0, references: 0, headings: 0, sections: 0, header: false, cover: false };
        let inRefs = false;

        // 1) paragraphs: spacing, alignment, indent, headings, hanging indent for references
        for (const p of Array.from(doc.getElementsByTagNameNS(W, "p"))) {
            const table = inTable(p);
            const text = textOf(p).trim();
            const heading = !table && isHeading(p, text);
            let isRef = false;

            if (REF_HEADING.test(text)) inRefs = true;
            else if (heading) inRefs = false;
            else if (inRefs && text && !table) isRef = true;

            if (!table) {
                const numbered = hasNumbering(p);
                const pPr = firstChildEnsure(p, "pPr");
                const oldJc = child(pPr, "jc");
                const wasCentered = !!oldJc && oldJc.getAttributeNS(W, "val") === "center";
                setAttrs(ensure(pPr, "spacing", P_ORDER), {
                    line: Math.round(o.spacing * 240), lineRule: "auto", before: 0, after: o.after * 20
                });

                let align = o.align;
                let keepCentered = false;
                if (heading) align = o.headings === "left" ? (align === "justify" ? "left" : align) : "center";
                else if (wasCentered && text.length <= 100 && !isRef && !/[.!?]["')\u201D]?$/.test(text)) { align = "center"; keepCentered = true; } // keep centered title lines (a centered line that ends like a sentence is body text and follows the template alignment)
                if (isRef) align = "left";
                setAttrs(ensure(pPr, "jc", P_ORDER), { val: ALIGNS[align] });
                if (heading) { ensure(pPr, "keepNext", P_ORDER); stats.headings++; }

                if (isRef) {
                    stats.references++;
                    if (["apa", "mla", "chicago"].includes(o.citation)) {
                        const ind = ensure(pPr, "ind", P_ORDER);
                        ["firstLine", "start", "end", "right"].forEach((a) => dropAttr(ind, a));
                        setAttrs(ind, { left: 720, hanging: 720 });
                    }
                } else if (!heading && !numbered && !keepCentered) {
                    if (o.indent > 0 && text.length >= 60) {
                        const ind = ensure(pPr, "ind", P_ORDER);
                        ["left", "start", "end", "right", "hanging"].forEach((a) => dropAttr(ind, a));
                        setAttrs(ind, { firstLine: twips(o.indent) });
                    } else if (child(pPr, "ind")) {
                        const ind = child(pPr, "ind");
                        ["firstLine", "hanging"].forEach((a) => dropAttr(ind, a));
                    }
                }
                stats.paragraphs++;
            }

            // 2) runs: font + size (also remove theme fonts, which would override ours); headings get bold
            for (const r of Array.from(p.getElementsByTagNameNS(W, "r"))) {
                const rPr = firstChildEnsure(r, "rPr");
                const f = ensure(rPr, "rFonts", R_ORDER);
                ["asciiTheme", "hAnsiTheme", "eastAsiaTheme", "cstheme"].forEach((a) => dropAttr(f, a));
                setAttrs(f, { ascii: o.font, hAnsi: o.font, cs: o.font, eastAsia: o.font });
                const half = Math.round(o.size * 2);
                setAttrs(ensure(rPr, "sz", R_ORDER), { val: half });
                setAttrs(ensure(rPr, "szCs", R_ORDER), { val: half });
                if (heading) {
                    dropAttr(ensure(rPr, "b", R_ORDER), "val");
                    dropAttr(ensure(rPr, "bCs", R_ORDER), "val");
                    const col = ensure(rPr, "color", R_ORDER);
                    ["themeColor", "themeShade", "themeTint"].forEach((a) => dropAttr(col, a));
                    setAttrs(col, { val: "000000" });
                    if (o.headings === "center-caps") dropAttr(ensure(rPr, "caps", R_ORDER), "val");
                }
            }
        }

        // 3) cover page (only when the student turned it on)
        const lines = coverLines(o.cover);
        if (lines.length) {
            const frag = deps.parse(`<w:root xmlns:w="${W}">${coverXml(lines, o)}</w:root>`);
            const first = body.firstChild;
            for (const n of Array.from(frag.documentElement.childNodes)) body.insertBefore(doc.importNode(n, true), first);
            stats.cover = true;
        }

        // 4) sections: paper size + margins
        let sects = Array.from(doc.getElementsByTagNameNS(W, "sectPr")).filter(
            (s) => s.parentNode === body || (s.parentNode && s.parentNode.localName === "pPr")
        );
        if (!sects.length) {
            const s = doc.createElementNS(W, "w:sectPr");
            body.appendChild(s);
            sects = [s];
        }
        const [pw, ph] = PAPER[o.paper];
        for (const s of sects) {
            const sz = ensure(s, "pgSz", S_ORDER);
            dropAttr(sz, "orient");
            setAttrs(sz, { w: pw, h: ph });
            setAttrs(ensure(s, "pgMar", S_ORDER), {
                top: twips(o.margins.top), right: twips(o.margins.right),
                bottom: twips(o.margins.bottom), left: twips(o.margins.left),
                header: 720, footer: 720, gutter: 0
            });
            stats.sections++;
        }

        // 5) header picture + page numbers: new header/footer parts, then point the sections at them
        const wantImage = o.header !== "none" && deps.header && deps.header.bytes;
        const wantNumber = o.pageNumbers !== "none";
        if (wantImage || wantNumber) {
            const relsPath = "word/_rels/document.xml.rels";
            let rels = await readText(zip, relsPath);
            let types = await readText(zip, "[Content_Types].xml");
            if (!rels || !types) throw new Error("This Word file is missing required parts.");
            const addRel = (id, kind, target) => { rels = rels.replace("</Relationships>", `<Relationship Id="${id}" Type="${R_NS}/${kind}" Target="${target}"/></Relationships>`); };
            const addType = (part, kind) => { types = types.replace("</Types>", `<Override PartName="/word/${part}" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.${kind}+xml"/></Types>`); };
            const refsToAdd = []; // { kind, type, id, first }

            let imgCx = 0, imgCy = 0;
            if (wantImage) {
                const textW = PAPER[o.paper][0] / 1440 - o.margins.left - o.margins.right;
                const wIn = Math.max(2, Math.min(o.header === "all" ? 4.4 : 5.8, textW));
                imgCx = Math.round(wIn * 914400);
                imgCy = Math.round(imgCx * deps.header.h / deps.header.w);
                zip.file("word/media/cvsuHeader.png", deps.header.bytes);
                if (!/Extension="png"/i.test(types)) types = types.replace(/(<Types[^>]*>)/, '$1<Default Extension="png" ContentType="image/png"/>');
            }
            const imageRels = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
                `<Relationship Id="rId1" Type="${R_NS}/image" Target="media/cvsuHeader.png"/></Relationships>`;
            const numAlign = o.pageNumbers === "bottom-center" ? "center" : "right";

            // default header: picture on every page (mode "all") and/or the top-right page number
            const defHeader = (wantImage && o.header === "all" ? imagePara("rId1", imgCx, imgCy) : "") +
                (o.pageNumbers === "top-right" ? pageNumberPara("right", o) : "");
            if (defHeader) {
                zip.file("word/cvsuHeaderDefault.xml", partXml("hdr", defHeader));
                if (wantImage && o.header === "all") zip.file("word/_rels/cvsuHeaderDefault.xml.rels", imageRels);
                addRel("rIdCvsuHD", "header", "cvsuHeaderDefault.xml"); addType("cvsuHeaderDefault.xml", "header");
                refsToAdd.push({ kind: "header", type: "default", id: "rIdCvsuHD" });
            }
            if (wantImage && o.header === "first") {
                zip.file("word/cvsuHeaderFirst.xml", partXml("hdr", imagePara("rId1", imgCx, imgCy)));
                zip.file("word/_rels/cvsuHeaderFirst.xml.rels", imageRels);
                addRel("rIdCvsuHF", "header", "cvsuHeaderFirst.xml"); addType("cvsuHeaderFirst.xml", "header");
                refsToAdd.push({ kind: "header", type: "first", id: "rIdCvsuHF", firstOnly: true });
            }
            if (o.pageNumbers === "bottom-center" || o.pageNumbers === "bottom-right") {
                zip.file("word/cvsuFooter.xml", partXml("ftr", pageNumberPara(numAlign, o)));
                addRel("rIdCvsuF", "footer", "cvsuFooter.xml"); addType("cvsuFooter.xml", "footer");
                refsToAdd.push({ kind: "footer", type: "default", id: "rIdCvsuF" });
                if (wantImage && o.header === "first") { // the cover / title page carries the header picture and no page number
                    zip.file("word/cvsuFooterFirst.xml", partXml("ftr", '<w:p><w:r><w:t xml:space="preserve"> </w:t></w:r></w:p>'));
                    addRel("rIdCvsuFF", "footer", "cvsuFooterFirst.xml"); addType("cvsuFooterFirst.xml", "footer");
                    refsToAdd.push({ kind: "footer", type: "first", id: "rIdCvsuFF", firstOnly: true });
                }
            }
            zip.file(relsPath, rels);
            zip.file("[Content_Types].xml", types);

            const usesFirstPage = refsToAdd.some((r) => r.type === "first");
            sects.forEach((s, idx) => {
                // a different first page is only for the very first section (cover / title page)
                if (usesFirstPage && idx === 0) {
                    ["header", "footer"].forEach((k) => kids(s, k + "Reference")
                        .filter((ref) => ref.getAttributeNS(W, "type") === "first").forEach((ref) => s.removeChild(ref)));
                    setAttrs(ensure(s, "titlePg", S_ORDER), {});
                    dropAttr(child(s, "titlePg"), "val");
                } else if (child(s, "titlePg")) {
                    s.removeChild(child(s, "titlePg"));
                    ["header", "footer"].forEach((k) => kids(s, k + "Reference")
                        .filter((ref) => ref.getAttributeNS(W, "type") === "first").forEach((ref) => s.removeChild(ref)));
                }
                // canonical order (header refs, then footer refs; "default" before "first"): some apps are strict about it
                const mine = refsToAdd.filter((r) => !(r.firstOnly && idx !== 0))
                    .sort((x, y) => (x.kind === y.kind ? 0 : x.kind === "header" ? -1 : 1) || (x.type === y.type ? 0 : x.type === "default" ? -1 : 1));
                for (const r of mine) {
                    kids(s, r.kind + "Reference")
                        .filter((ref) => (ref.getAttributeNS(W, "type") || "default") === r.type)
                        .forEach((ref) => s.removeChild(ref));
                }
                for (const r of mine.slice().reverse()) {
                    const ref = doc.createElementNS(W, "w:" + r.kind + "Reference");
                    setAttrs(ref, { type: r.type });
                    ref.setAttributeNS(R_NS, "r:id", r.id);
                    s.insertBefore(ref, s.firstChild);
                }
            });
            stats.header = !!wantImage;
        }

        const out = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
            deps.serialize(doc).replace(/^<\?xml[^>]*\?>\s*/, "");
        zip.file("word/document.xml", out);
        const data2 = await zip.generateAsync({ type: deps.outputType || "uint8array", compression: "DEFLATE", mimeType: DOCX_MIME });
        return { data: data2, stats };
    }

    /* ---------- text for the preview: [{ text, heading }] ---------- */
    async function extractText(data, deps, limit) {
        const zip = await deps.JSZip.loadAsync(data);
        const xml = await readText(zip, "word/document.xml");
        if (!xml) throw new Error("This does not look like a Word (.docx) file.");
        if (/<!DOCTYPE|<!ENTITY/i.test(xml)) throw new Error("This document contains unsupported content.");
        const doc = deps.parse(xml);
        const out = [];
        let chars = 0;
        for (const p of Array.from(doc.getElementsByTagNameNS(W, "p"))) {
            if (inTable(p)) continue;
            const text = textOf(p).trim();
            if (!text) continue;
            out.push({ text: text.slice(0, 2000), heading: isHeading(p, text) });
            chars += text.length;
            if (out.length >= (limit || 400) || chars > 60000) break;
        }
        return out;
    }

    /* ---------- default libraries for the browser ---------- */
    function browserDeps() {
        return {
            JSZip: window.JSZip,
            outputType: "uint8array",
            parse(xml) {
                const d = new DOMParser().parseFromString(xml, "application/xml");
                if (d.getElementsByTagName("parsererror").length) throw new Error("Could not read this Word file.");
                return d;
            },
            serialize: (d) => new XMLSerializer().serializeToString(d)
        };
    }

    return { format, extractText, sanitize, coverLines, browserDeps, DOCX_MIME, REF_HEADING, FONTS, PAPER, COVER_FIELDS };
});
