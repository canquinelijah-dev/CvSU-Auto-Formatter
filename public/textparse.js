/* textparse.js
 * Turns plain text / Markdown into paragraphs [{ text, level }] (level 0 = body, 1-3 = heading).
 * Used by BOTH the server (convert.js) and the browser (live preview), so they always agree.
 * It also owns looksLikeHeading(), the one rule for "is this short line a heading?".
 */
(function (root, factory) {
    if (typeof module === "object" && module.exports) module.exports = factory();
    else root.TextParse = factory();
})(typeof self !== "undefined" ? self : this, function () {
    "use strict";

    const NAMED = /^(chapter\s+[\w.]+|abstract|acknowledg\w+|dedication|table of contents|list of (tables|figures|appendices)|introduction|background of the study|statement of the problem|review of related literature|methodology|methods|results( and discussion)?|summary|conclusions?|recommendations?|references|bibliography|works cited|literature cited|appendi(x|ces)\b.*|curriculum vitae)$/i;

    function looksLikeHeading(t) {
        t = String(t || "").trim();
        if (!t || t.length > 80 || /[.,;:]$/.test(t)) return false;
        if (NAMED.test(t)) return true;
        return t.length >= 3 && /[A-Z]/.test(t) && t === t.toUpperCase() && t.split(/\s+/).length <= 10;
    }

    const mdInline = (s) => s.replace(/!\[([^\]]*)\]\([^)]*\)/g, "$1").replace(/\[([^\]]+)\]\([^)]*\)/g, "$1")
        .replace(/(\*\*|__)(.*?)\1/g, "$2").replace(/(^|[^*])\*(?!\s)([^*]+)\*/g, "$1$2").replace(/`([^`]*)`/g, "$1");

    function textToParas(text, isMd) {
        const lines = String(text).split("\n");
        const noBlank = !lines.some((l) => !l.trim()) && lines.length > 1; // every line is its own paragraph
        const out = [];
        let buf = [];
        const flush = () => {
            if (!buf.length) return;
            const t = buf.join(" ").replace(/\s+/g, " ").trim();
            out.push({ text: t, level: !isMd && buf.length === 1 && looksLikeHeading(t) ? 1 : 0 });
            buf = [];
        };
        for (const raw of lines) {
            const line = raw.trimEnd();
            if (!line.trim()) { flush(); continue; }
            if (isMd) {
                const h = /^(#{1,6})\s+(.*)$/.exec(line);
                if (h) { flush(); out.push({ text: mdInline(h[2]), level: Math.min(h[1].length, 3) }); continue; }
                const li = /^\s*([-*+]|\d+[.)])\s+(.*)$/.exec(line);
                if (li) { flush(); out.push({ text: (/\d/.test(li[1]) ? li[1] + " " : "\u2022 ") + mdInline(li[2]), level: 0 }); continue; }
                buf.push(mdInline(line.trim()));
            } else buf.push(line.trim());
            if (noBlank) flush();
        }
        flush();
        return out;
    }

    function decode(bytes) {
        let s;
        try { s = new TextDecoder("utf-8", { fatal: true }).decode(bytes); } catch (e) { s = new TextDecoder("windows-1252").decode(bytes); }
        return s.replace(/^\uFEFF/, "").replace(/\r\n?/g, "\n");
    }

    return { looksLikeHeading, textToParas, mdInline, decode };
});
