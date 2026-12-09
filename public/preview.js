/* preview.js (progress 7+)
 * A real page-by-page preview. It lays the student's own text out on virtual 8.5x11 / A4 / long-bond pages
 * using the SAME numbers the formatter uses (font, size, spacing, margins, indent, header picture, cover page),
 * so what you see is close to what Word will show. Pages are measured in the browser, split across pages, and
 * scaled to fit any screen. Nothing here sends anything anywhere.
 */
const Preview = (() => {
    "use strict";
    const IN = 96;                                   // 1 inch = 96 CSS pixels (virtual page units)
    const PAGE = { short: [8.5, 11], a4: [8.27, 11.69], long: [8.5, 13] };
    const MAX_PAGES = 8;                             // preview shows the first pages; the file itself is complete
    const STACKS = {
        "Times New Roman": "'Times New Roman',Times,'Liberation Serif',serif",
        "Arial": "Arial,Helvetica,'Liberation Sans',sans-serif",
        "Calibri": "Calibri,Carlito,'Segoe UI',Arial,sans-serif",
        "Cambria": "Cambria,Caladea,Georgia,serif",
        "Georgia": "Georgia,'DejaVu Serif',serif",
        "Garamond": "Garamond,'EB Garamond','Times New Roman',serif",
        "Book Antiqua": "'Book Antiqua',Palatino,'Palatino Linotype','URW Palladio L',serif",
        "Century Gothic": "'Century Gothic',Futura,'Trebuchet MS',sans-serif",
        "Tahoma": "Tahoma,Verdana,sans-serif",
        "Verdana": "Verdana,Geneva,'DejaVu Sans',sans-serif",
        "Courier New": "'Courier New',Courier,'Liberation Mono',monospace"
    };
    const BEFORE = {   // how a plain, unformatted paper looks
        paper: "short", font: "Calibri", size: 11, spacing: 1, after: 8, indent: 0, align: "left", headings: "left",
        pageNumbers: "none", header: "none", citation: "none", margins: { top: 1, bottom: 1, left: 1, right: 1 }, cover: null
    };
    const REF_HEADING = /^(references|bibliography|works cited|literature cited)$/i;
    const LIST_ITEM = /^(\u2022|\d+[.)])\s/;
    const HEADER_IMG = "assets/cvsu-header.png";
    let HEADER_RATIO = 203 / 818;                    // corrected from the real picture once it loads

    const SAMPLE = [
        { text: "Chapter 1", heading: true },
        { text: "Introduction", heading: true },
        { text: "Preparing a manuscript takes more than good ideas. Many students lose hours adjusting margins, spacing and fonts before they can submit their work to an adviser. This sample text shows how your paper will look once a template is applied." },
        { text: "Pick a document type and a template on the left, then upload your file. The preview switches from this sample to your own text right away, and it updates whenever you change a setting, so you can compare the Before and After pages before you format anything." },
        { text: "A formatted paper has a consistent font, line spacing and alignment, margins that leave room for binding, and page numbers in the place your adviser expects. Headings are bold, and reference entries get a hanging indent so each source is easy to find." },
        { text: "The background of the study describes the problem the research tries to solve and why it matters to the community. Good formatting does not change what you wrote; it only makes the paper easier to read, easier to review, and easier to approve on the first submission." },
        { text: "Statement of the Problem", heading: true },
        { text: "This study aims to answer the following questions: first, how do students currently format their academic papers; second, how much time does manual formatting take; and third, how can ready-made templates reduce errors and save time before submission." },
        { text: "Scope and Limitations", heading: true },
        { text: "The study covers undergraduate manuscripts submitted within the campus. Text, headings and references are formatted automatically, while images, tables and other complex layouts should be checked by hand after the file is generated." },
        { text: "References", heading: true },
        { text: "Santos, J. (2020). Formatting habits of college students. Journal of Academic Writing, 4(3), 11-24." },
        { text: "Reyes, M. (2019). A practical guide to manuscript preparation. Cavite Academic Press." }
    ];

    let host, viewer, measurer, cfg = { mode: "after", zoom: 1 }, last = null, timer = 0, token = 0, ro = null, headerReady = false;

    /* ---------- building a paragraph (used for measuring AND for the visible page) ---------- */
    const pt2px = (pt) => (pt * 96) / 72;
    function baseStyle(el, o) {
        const s = el.style;
        s.margin = "0"; s.padding = "0";
        s.fontFamily = STACKS[o.font] || STACKS["Times New Roman"];
        s.fontSize = pt2px(o.size) + "px";
        s.lineHeight = String(o.spacing * 1.15);
        s.color = "#111";
        s.overflowWrap = "anywhere";
        s.whiteSpace = "normal";
    }
    function buildP(item, o) {
        const p = document.createElement("p");
        p.textContent = item.text;
        baseStyle(p, o);
        const s = p.style;
        s.marginBottom = pt2px(o.after) + "px";
        if (item.cover) {
            s.textAlign = "center"; s.marginTop = (item.before / 15) + "px"; s.marginBottom = "0";
            s.lineHeight = String(1.5 * 1.15); if (item.b) s.fontWeight = "700";
            return p;
        }
        if (item.heading) {
            s.fontWeight = "700";
            s.textAlign = o.headings === "left" ? (o.align === "justify" ? "left" : o.align) : "center";
            if (o.headings === "center-caps") s.textTransform = "uppercase";
            return p;
        }
        if (item.ref) {
            s.textAlign = "left";
            if (["apa", "mla", "chicago"].includes(o.citation)) { s.paddingLeft = "48px"; s.textIndent = "-48px"; }
            return p;
        }
        s.textAlign = o.align === "justify" ? "justify" : o.align;
        if (!item.cont && o.indent > 0 && item.text.length >= 60 && !LIST_ITEM.test(item.text)) s.textIndent = o.indent * IN + "px";
        return p;
    }

    /* ---------- laying the text out on pages ---------- */
    function markReferences(items) {
        let inRefs = false;
        return items.map((it) => {
            if (it.heading) { inRefs = REF_HEADING.test(it.text.trim()); return { ...it }; }
            return { ...it, ref: inRefs };
        });
    }
    const headerWidthIn = (o) => Math.max(2, Math.min(o.header === "all" ? 4.4 : 5.8, PAGE[o.paper][0] - o.margins.left - o.margins.right));
    function headerBlock(o) { // [image width px, extra px pushed into the body on pages that carry the header]
        const w = headerWidthIn(o) * IN, h = w * HEADER_RATIO;
        return { w, h, extra: Math.max(0, 0.5 * IN + h + 8 - o.margins.top * IN) };
    }

    function layout(items, o) {
        const [pwIn, phIn] = PAGE[o.paper] || PAGE.short;
        const Wpx = pwIn * IN, Hpx = phIn * IN;
        const m = o.margins, contentW = Wpx - (m.left + m.right) * IN, baseH = Hpx - (m.top + m.bottom) * IN;
        const hb = headerBlock(o);
        const hasHeader = (idx) => o.header === "all" || (o.header === "first" && idx === 0);
        const availFor = (idx) => baseH - (hasHeader(idx) ? hb.extra : 0);
        const pages = [];
        let truncated = false;

        const lines = (typeof DocxFormatter !== "undefined" && o.cover) ? DocxFormatter.coverLines(o.cover) : [];
        if (lines.length) pages.push({ idx: 0, cover: lines.map((l) => ({ text: l.t, b: l.b, before: l.before, cover: true })), nodes: [] });

        measurer.style.width = contentW + "px";
        measurer.replaceChildren();
        const queue = markReferences(items);
        let page = { idx: pages.length, nodes: [] };
        const flush = () => {
            let carry = null;
            if (page.nodes.length > 1 && page.nodes[page.nodes.length - 1].heading) carry = page.nodes.pop(); // never leave a heading alone at the bottom
            pages.push(page);
            page = { idx: pages.length, nodes: [] };
            measurer.replaceChildren();
            if (carry) { page.nodes.push(carry); measurer.appendChild(buildP(carry, o)); }
        };
        let qi = 0, guard = 0;
        for (; qi < queue.length; qi++) {
            if (pages.length >= MAX_PAGES) { truncated = true; break; }
            if (++guard > 5000) break;
            const it = queue[qi];
            const avail = availFor(page.idx);
            const el = buildP(it, o);
            measurer.appendChild(el);
            if (measurer.offsetHeight <= avail) { page.nodes.push(it); continue; }
            measurer.removeChild(el);
            const words = it.text.split(" ");
            if (!it.heading && words.length > 6) {                      // split the paragraph where the page ends
                let lo = 0, hi = words.length - 1;
                while (lo < hi) {
                    const mid = Math.ceil((lo + hi) / 2);
                    el.textContent = words.slice(0, mid).join(" ");
                    measurer.appendChild(el);
                    const ok = measurer.offsetHeight <= avail;
                    measurer.removeChild(el);
                    if (ok) lo = mid; else hi = mid - 1;
                }
                if (lo >= 4) {
                    page.nodes.push({ ...it, text: words.slice(0, lo).join(" ") });
                    queue.splice(qi + 1, 0, { ...it, text: words.slice(lo).join(" "), cont: true });
                    flush();
                    continue;
                }
            }
            if (page.nodes.length === 0) { page.nodes.push(it); flush(); }   // taller than a page: place it anyway
            else { flush(); qi--; }                                           // try again on a fresh page
        }
        if (page.nodes.length && pages.length < MAX_PAGES) pages.push(page);
        else if (page.nodes.length) truncated = true;
        measurer.replaceChildren();
        pages.forEach((p, i) => { p.idx = i; });
        return { pages, truncated, Wpx, Hpx, o, hb, hasHeader, contentW };
    }

    /* ---------- drawing pages ---------- */
    function sheet(L, page) {
        const { o, Wpx, Hpx, hb } = L, m = o.margins;
        const sh = document.createElement("div");
        sh.className = "pv-sheet";
        sh.style.width = Wpx + "px"; sh.style.height = Hpx + "px";
        const hdr = L.hasHeader(page.idx);
        if (hdr) {
            const img = document.createElement("img");
            img.className = "pv-hdr"; img.src = HEADER_IMG; img.alt = "";
            img.style.width = hb.w + "px"; img.style.left = (Wpx - hb.w) / 2 + "px"; img.style.top = 0.5 * IN + "px";
            sh.appendChild(img);
        }
        const body = document.createElement("div");
        body.className = "pv-body";
        const top = m.top * IN + (hdr ? hb.extra : 0);
        body.style.left = m.left * IN + "px"; body.style.top = top + "px";
        body.style.width = L.contentW + "px"; body.style.height = Hpx - top - m.bottom * IN + "px";
        (page.cover || page.nodes).forEach((n) => body.appendChild(buildP(n, o)));
        sh.appendChild(body);
        const showNum = o.pageNumbers !== "none" && !(o.header === "first" && page.idx === 0);
        if (showNum) {
            const n = document.createElement("div");
            n.className = "pv-num"; n.textContent = String(page.idx + 1);
            n.style.fontFamily = STACKS[o.font] || STACKS["Times New Roman"]; n.style.fontSize = pt2px(o.size) + "px";
            if (o.pageNumbers === "top-right") { n.style.top = 0.5 * IN + "px"; n.style.right = m.right * IN + "px"; }
            else { n.style.bottom = 0.5 * IN + "px"; if (o.pageNumbers === "bottom-center") { n.style.left = "0"; n.style.width = "100%"; n.style.textAlign = "center"; } else n.style.right = m.right * IN + "px"; }
            sh.appendChild(n);
        }
        return sh;
    }

    function track(kind, title, L, note) {
        const t = document.createElement("section");
        t.className = "pv-track"; t.dataset.kind = kind;
        const h = document.createElement("h4");
        h.className = "pv-title"; h.textContent = title;
        t.appendChild(h);
        L.pages.forEach((page) => {
            const fig = document.createElement("figure");
            fig.className = "pv-page";
            const wrap = document.createElement("div");
            wrap.className = "pv-wrap"; wrap.dataset.w = L.Wpx; wrap.dataset.h = L.Hpx;
            wrap.appendChild(sheet(L, page));
            const cap = document.createElement("figcaption");
            cap.textContent = `Page ${page.idx + 1}`;
            fig.append(wrap, cap);
            t.appendChild(fig);
        });
        if (note) { const n = document.createElement("p"); n.className = "pv-more"; n.textContent = note; t.appendChild(n); }
        return t;
    }

    function fit() { // scale every page to the width of its column
        if (!viewer) return;
        viewer.querySelectorAll(".pv-track").forEach((t) => {
            const avail = Math.max(120, t.clientWidth - 2);
            t.querySelectorAll(".pv-wrap").forEach((w) => {
                const k = (avail * cfg.zoom) / Number(w.dataset.w);
                w.style.width = Number(w.dataset.w) * k + "px";
                w.style.height = Number(w.dataset.h) * k + "px";
                const s = w.firstChild; s.style.transform = `scale(${k})`;
            });
        });
    }

    function draw() {
        if (!last || !viewer) return;
        const my = ++token;
        const after = layout(last.items || SAMPLE, last.opts);
        const before = layout(last.items || SAMPLE, { ...BEFORE, paper: last.opts.paper });
        if (my !== token) return;
        const more = (L) => (L.truncated ? `Preview shows the first ${MAX_PAGES} pages. Your Word file will contain everything.` : "");
        viewer.replaceChildren(
            track("before", "Before", before, more(before)),
            track("after", last.label ? `After · ${last.label}` : "After", after, more(after))
        );
        viewer.dataset.mode = cfg.mode;
        fit();
        if (last.onInfo) last.onInfo({ afterPages: after.pages.length + (after.truncated ? "+" : ""), beforePages: before.pages.length + (before.truncated ? "+" : "") });
    }

    /* ---------- public ---------- */
    function init(el) {
        host = el; viewer = host.querySelector(".pv-viewer");
        measurer = document.createElement("div");
        measurer.className = "pv-measure";
        measurer.setAttribute("aria-hidden", "true");
        document.body.appendChild(measurer);
        const probe = new Image();
        probe.onload = () => { if (probe.naturalWidth) { HEADER_RATIO = probe.naturalHeight / probe.naturalWidth; headerReady = true; draw(); } };
        probe.src = HEADER_IMG;
        if (window.ResizeObserver) { ro = new ResizeObserver(() => fit()); ro.observe(viewer); }
        else window.addEventListener("resize", fit);
        if (document.fonts && document.fonts.ready) document.fonts.ready.then(() => draw());
    }
    // data = { items | null (sample), opts (already sanitized), label, onInfo }
    function update(data, immediate) {
        last = data;
        clearTimeout(timer);
        if (immediate) draw(); else timer = setTimeout(draw, 120);
    }
    function setMode(m) { cfg.mode = m; if (viewer) viewer.dataset.mode = m; fit(); }
    function setZoom(z) { cfg.zoom = Math.min(2, Math.max(0.5, z)); fit(); return cfg.zoom; }

    // a tiny page drawing for the template cards (margins, spacing, header and alignment are all visible)
    function thumb(o) {
        const [w, h] = PAGE[o.paper] || PAGE.short;
        const t = document.createElement("div");
        t.className = "th";
        t.style.aspectRatio = `${w} / ${h}`;
        const pct = (v, base) => (v / base * 100) + "%";
        const inner = document.createElement("div");
        inner.className = "th-in";
        inner.style.padding = `${pct(o.margins.top, w)} ${pct(o.margins.right, w)} ${pct(o.margins.bottom, w)} ${pct(o.margins.left, w)}`;
        if (o.header !== "none") { const b = document.createElement("i"); b.className = "th-hdr"; inner.appendChild(b); }
        const hd = document.createElement("i");
        hd.className = "th-head"; hd.style.margin = o.headings === "left" ? "0 auto 0 0" : "0 auto"; hd.style.width = o.headings === "left" ? "40%" : "55%";
        inner.appendChild(hd);
        const body = document.createElement("i");
        body.className = "th-body";
        const gap = Math.round(2 + o.spacing * 2.6);
        body.style.backgroundImage = `repeating-linear-gradient(to bottom, currentColor 0 1px, transparent 1px ${gap}px)`;
        body.style.width = o.align === "justify" ? "100%" : "88%";
        inner.appendChild(body);
        if (o.pageNumbers !== "none") {
            const n = document.createElement("b"); n.className = "th-num";
            n.dataset.pos = o.pageNumbers; inner.appendChild(n);
        }
        t.appendChild(inner);
        return t;
    }

    return { init, update, setMode, setZoom, thumb, BEFORE, SAMPLE, STACKS };
})();
