"use strict";
/* Run with:  npm test
 * Starts the server on a random port and checks the security rules. Uses the real formatter when
 * @xmldom/xmldom is installed (it is after `npm install`). */
const http = require("http");
const JSZip = require("jszip");
const { createServer, realDeps } = require("./server.js");
const Formatter = require("./public/formatter.js");

let deps, real = true;
try { deps = realDeps(); } catch (e) {
    real = false; // no xmldom here: use a stand-in formatter so the rest of the security layer can still be tested
    deps = { JSZip, sanitize: Formatter.sanitize, formatDocx: async (buf) => ({ data: Buffer.from(buf), stats: { paragraphs: 0, references: 0, sections: 1 } }) };
}

// a tiny one-page PDF with real text, built by hand so the test needs no PDF library
function miniPdf(lines) {
    const text = lines.map((l, i) => `BT /F1 12 Tf 72 ${720 - i * 18} Td (${l.replace(/[()\\]/g, "")}) Tj ET`).join("\n");
    const objs = ["<< /Type /Catalog /Pages 2 0 R >>", "<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
        "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 4 0 R /Resources << /Font << /F1 5 0 R >> >> >>",
        `<< /Length ${text.length} >>\nstream\n${text}\nendstream`, "<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>"];
    let out = "%PDF-1.4\n"; const off = [];
    objs.forEach((o, i) => { off.push(out.length); out += `${i + 1} 0 obj\n${o}\nendobj\n`; });
    const x = out.length;
    out += `xref\n0 ${objs.length + 1}\n0000000000 65535 f \n` + off.map((n) => String(n).padStart(10, "0") + " 00000 n \n").join("") +
        `trailer\n<< /Size ${objs.length + 1} /Root 1 0 R >>\nstartxref\n${x}\n%%EOF`;
    return Buffer.from(out, "latin1");
}
async function odt(paras) {
    const z = new JSZip();
    z.file("mimetype", "application/vnd.oasis.opendocument.text");
    z.file("content.xml", '<?xml version="1.0"?><office:document-content xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0"><office:body><office:text><text:h text:outline-level="1">Chapter 1</text:h>' + paras.map((p) => `<text:p>${p}</text:p>`).join("") + "</office:text></office:body></office:document-content>");
    return z.generateAsync({ type: "nodebuffer" });
}

async function docx(extra = {}) {
    const z = new JSZip();
    z.file("[Content_Types].xml", '<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/></Types>');
    z.file("_rels/.rels", '<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"/>');
    z.file("word/_rels/document.xml.rels", '<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>');
    z.file("word/document.xml", '<?xml version="1.0"?><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p><w:r><w:t>Hello world. This is a test paragraph for the formatter.</w:t></w:r></w:p></w:body></w:document>');
    for (const k in extra) z.file(k, extra[k]);
    return z.generateAsync({ type: "nodebuffer" });
}

function call(port, method, path, { body, headers = {} } = {}) {
    return new Promise((resolve, reject) => {
        const req = http.request({ host: "127.0.0.1", port, method, path, headers }, (res) => {
            const chunks = [];
            res.on("data", (c) => chunks.push(c));
            res.on("end", () => resolve({ status: res.statusCode, headers: res.headers, body: Buffer.concat(chunks) }));
        });
        req.on("error", reject);
        if (body) req.write(body);
        req.end();
    });
}
const post = (port, buf, extra = {}, q = "o=%7B%7D&n=my%20paper.docx") => call(port, "POST", "/api/format?" + q, {
    body: buf, headers: { "Content-Type": "application/octet-stream", "Content-Length": buf.length, "X-Requested-With": "cvsu-formatter", ...extra }
});

let passed = 0, failed = 0;
function check(name, ok, info) { ok ? passed++ : failed++; console.log(`${ok ? "PASS" : "FAIL"}  ${name}${ok ? "" : "  -> " + info}`); }

(async () => {
    const base = { quiet: true, publicDir: __dirname + "/public", jszipFile: require.resolve("jszip/dist/jszip.min.js"), maxUploadBytes: 200000 };
    const app = createServer({ ...base, port: 0 }, deps);
    await new Promise((r) => app.server.listen(0, "127.0.0.1", r));
    const port = app.server.address().port;
    const good = await docx();

    let r = await call(port, "GET", "/");
    check("home page loads with CSP, nosniff, no-framing", r.status === 200 && /script-src 'self'/.test(r.headers["content-security-policy"]) && r.headers["x-content-type-options"] === "nosniff" && r.headers["x-frame-options"] === "DENY", r.status);
    r = await call(port, "GET", "/..%2fserver.js");
    check("path traversal is refused", r.status === 404, r.status);
    r = await call(port, "GET", "/package.json");
    check("only whitelisted files are served", r.status === 404, r.status);
    r = await call(port, "PUT", "/api/format");
    check("wrong method gets 405", r.status === 405, r.status);

    r = await call(port, "POST", "/api/format", { body: good, headers: { "Content-Type": "application/octet-stream", "Content-Length": good.length } });
    check("POST without the X-Requested-With header is refused", r.status === 403, r.status);
    r = await post(port, good, { Origin: "https://evil.example" });
    check("POST from another website is refused", r.status === 403, r.status);
    r = await post(port, Buffer.concat([Buffer.from("not a docx file, padding padding padding padding padding padding"), Buffer.alloc(60, 0)]));
    check("unknown binary upload is refused (415)", r.status === 415, r.status);
    r = await post(port, await docx({ "word/vbaProject.bin": "x" }));
    check("macro content is refused (422)", r.status === 422, r.status);
    const noDoc = new JSZip(); noDoc.file("hello.txt", "x".repeat(200));
    r = await post(port, await noDoc.generateAsync({ type: "nodebuffer" }));
    check("zip that is not a Word file is refused", r.status === 415, r.status);
    r = await post(port, Buffer.alloc(300000, 1));
    check("oversize upload is refused (413)", r.status === 413, r.status);
    r = await post(port, good, {}, "o=not-json");
    check("bad options are refused (400)", r.status === 400, r.status);
    r = await post(port, good, { "Content-Type": "text/plain" });
    check("wrong content type is refused", r.status === 415, r.status);

    r = await post(port, good);
    const out = JSON.parse(r.body.toString() || "{}");
    check("valid file is accepted (201) with a 256-bit id", r.status === 201 && /^[A-Za-z0-9_-]{43}$/.test(out.id), r.status);
    const dl = await call(port, "GET", "/api/files/" + out.id);
    check("download works, as an attachment, not cached", dl.status === 200 && /attachment/.test(dl.headers["content-disposition"]) && dl.headers["cache-control"] === "no-store" && dl.body[0] === 0x50, dl.status);
    check("file name from the client is cleaned", out.name === "my paper_formatted.docx", out.name);
    r = await call(port, "GET", "/api/files/" + "A".repeat(43));
    check("guessing an id gives 404", r.status === 404, r.status);
    r = await call(port, "DELETE", "/api/files/" + out.id, { headers: { "X-Requested-With": "cvsu-formatter", "X-Delete-Token": "wrong" } });
    check("delete with the wrong key does nothing (404)", r.status === 404 && (await call(port, "GET", "/api/files/" + out.id)).status === 200, r.status);
    r = await call(port, "DELETE", "/api/files/" + out.id, { headers: { "X-Requested-With": "cvsu-formatter", "X-Delete-Token": out.deleteToken } });
    check("delete with the right key erases it (204)", r.status === 204 && (await call(port, "GET", "/api/files/" + out.id)).status === 404, r.status);
    check("memory store is empty afterwards", app.store.size === 0, app.store.size);

    // ----- other file types -----
    if (deps.probe) await deps.probe();
    const types = deps.listTypes ? deps.listTypes() : [".docx"];
    const caps = JSON.parse((await call(port, "GET", "/api/capabilities")).body.toString());
    check("capabilities lists the accepted types", caps.extensions.includes(".docx") && caps.extensions.includes(".txt"), JSON.stringify(caps));
    const grab = async (r) => { const o = JSON.parse(r.body.toString()); const f = await call(port, "GET", "/api/files/" + o.id); const z = await JSZip.loadAsync(f.body); return { o, xml: await z.file("word/document.xml").async("string") }; };
    r = await post(port, Buffer.from("CHAPTER 1\n\nThis is the first paragraph of a plain text file.\nIt wraps onto a second line.\n\nReferences\n\nSantos, J. (2020). A title. Journal."), {}, "o=%7B%7D&n=notes.txt");
    let g = r.status === 201 ? await grab(r) : null;
    check("plain .txt is converted and formatted", !!g && g.o.converted && g.o.source === "txt" && /first paragraph of a plain text file\. It wraps/.test(g.xml) && /w:pgMar/.test(g.xml), r.status + " " + r.body);
    r = await post(port, Buffer.from("# Title\n\nSome **bold** text with a [link](http://x.y).\n\n- one\n- two"), {}, "o=%7B%7D&n=readme.md");
    g = r.status === 201 ? await grab(r) : null;
    check(".md is converted (marks removed, headings kept)", !!g && g.o.source === "md" && /Heading1/.test(g.xml) && /Some bold text with a link\./.test(g.xml) && !/\*\*/.test(g.xml), r.status + " " + r.body);
    r = await post(port, await odt(["First paragraph from ODT.", "Second   paragraph."]), {}, "o=%7B%7D&n=a.odt");
    g = r.status === 201 ? await grab(r) : null;
    check(".odt is converted", !!g && g.o.source === "odt" && /First paragraph from ODT\./.test(g.xml), r.status + " " + r.body);
    if (types.includes(".pdf")) {
        r = await post(port, miniPdf(["Hello from a PDF file. This line is long enough to be body text.", "Second line continues the same paragraph here."]), {}, "o=%7B%7D&n=a.pdf");
        g = r.status === 201 ? await grab(r) : null;
        check(".pdf text is extracted and formatted", !!g && g.o.source === "pdf" && /Hello from a PDF file\./.test(g.xml), r.status + " " + r.body);
        r = await post(port, miniPdf(["x"]), {}, "o=%7B%7D&n=blank.pdf");
        check("PDF without real text is refused (422)", r.status === 422, r.status);
        r = await post(port, Buffer.concat([Buffer.from("%PDF-1.4\n"), Buffer.alloc(300, 7)]), {}, "o=%7B%7D&n=bad.pdf");
        check("broken PDF is refused", r.status === 415 || r.status === 422, r.status);
    } else console.log("SKIP  PDF tests (pdfjs-dist not available or Node older than 22.13)");
    const sheet = new JSZip(); sheet.file("[Content_Types].xml", "<x/>"); sheet.file("xl/workbook.xml", "<x/>".repeat(40));
    r = await post(port, await sheet.generateAsync({ type: "nodebuffer" }), {}, "o=%7B%7D&n=a.xlsx");
    check("Excel/PowerPoint files are refused (415)", r.status === 415, r.status);
    r = await post(port, Buffer.from([...Array(400).keys()].map((i) => i % 256)), {}, "o=%7B%7D&n=a.bin");
    check("binary junk is refused (415)", r.status === 415, r.status);
    if (!types.includes(".rtf")) {
        r = await post(port, Buffer.from("{\\rtf1\\ansi Hello}"), {}, "o=%7B%7D&n=a.rtf");
        check("RTF is refused politely when LibreOffice is off (501)", r.status === 501, r.status);
    }
    await app.close();

    // expiry
    const quick = createServer({ ...base, ttlMs: 300, sweepMs: 100 }, deps);
    await new Promise((x) => quick.server.listen(0, "127.0.0.1", x));
    const qp = quick.server.address().port;
    const made = JSON.parse((await post(qp, good)).body.toString());
    const before = (await call(qp, "GET", "/api/files/" + made.id)).status;
    await new Promise((x) => setTimeout(x, 700));
    check("file is erased automatically after its time is up", before === 200 && quick.store.size === 0 && (await call(qp, "GET", "/api/files/" + made.id)).status === 404, `before=${before} size=${quick.store.size}`);
    await quick.close();

    // progress 7+: images, live preview endpoint, header picture, cover page, templates
    const feat = createServer({ ...base }, deps);
    await new Promise((x) => feat.server.listen(0, "127.0.0.1", x));
    const fp = feat.server.address().port;
    const logo = await call(fp, "GET", "/assets/cvsu-logo.png");
    check("logo is served as an image (the old server returned 404 for it)", logo.status === 200 && logo.headers["content-type"] === "image/png" && logo.body.length > 1000, logo.status);
    const hdrImg = await call(fp, "GET", "/assets/cvsu-header.png");
    check("CvSU header picture is served", hdrImg.status === 200 && hdrImg.headers["content-type"] === "image/png", hdrImg.status);
    check("assets path cannot escape the public folder", (await call(fp, "GET", "/assets/../server.js")).status === 404 && (await call(fp, "GET", "/assets/%2e%2e/server.js")).status === 404);
    const txt = Buffer.from("CHAPTER 1\n\nHello there. This is a paragraph.\n\nReferences\n\nSantos, J. (2020). A title.");
    const xh = { "Content-Type": "application/octet-stream", "Content-Length": txt.length, "X-Requested-With": "cvsu-formatter" };
    const ex = await call(fp, "POST", "/api/extract?n=a.txt", { body: txt, headers: xh });
    let exj = {}; try { exj = JSON.parse(ex.body.toString()); } catch (e) {}
    check("preview endpoint returns the paragraphs of a .txt file", ex.status === 200 && Array.isArray(exj.paras) && (!real || (exj.paras.length === 4 && exj.paras[0].heading === true)), ex.status + " " + ex.body.toString().slice(0, 120));
    check("preview endpoint needs the same-site header", (await call(fp, "POST", "/api/extract?n=a.txt", { body: txt, headers: { ...xh, "X-Requested-With": "" } })).status === 403);
    check("preview endpoint refuses other content types", (await call(fp, "POST", "/api/extract?n=a.txt", { body: txt, headers: { ...xh, "Content-Type": "text/plain" } })).status === 415);
    check("preview endpoint is POST only", (await call(fp, "GET", "/api/extract")).status === 405);
    check("preview endpoint stores nothing", feat.store.size === 0);
    if (real) {
        const o = { paper: "a4", header: "first", pageNumbers: "bottom-center", indent: 0.5, headings: "center-caps",
            cover: { on: true, college: "College of <Arts> & Sciences", title: "My \u0007 Title", name: "Juan" } };
        const fr = await post(fp, txt, {}, "o=" + encodeURIComponent(JSON.stringify(o)) + "&n=a.txt");
        const fj = JSON.parse(fr.body.toString());
        const out = await call(fp, "GET", "/api/files/" + fj.id);
        const oz = await JSZip.loadAsync(out.body);
        const doc = await oz.file("word/document.xml").async("string");
        const ct = await oz.file("[Content_Types].xml").async("string");
        check("formatted file carries the CvSU header picture", fr.status === 201 && fj.stats.header === true && !!oz.file("word/media/cvsuHeader.png") && !!oz.file("word/cvsuHeaderFirst.xml") && /Extension="png"/.test(ct) && /<w:titlePg/.test(doc), fr.status);
        check("cover page text is escaped and control characters removed", fj.stats.cover === true && doc.includes("College of &lt;Arts&gt; &amp; Sciences") && !doc.includes("\u0007") && doc.includes("MY TITLE"), "cover");
        check("headings are detected and bold + caps are applied", fj.stats.headings >= 2 && /<w:caps\/>/.test(doc) && /<w:b\/>/.test(doc), JSON.stringify(fj.stats));
        const ref = oz.file("word/_rels/document.xml.rels") ? await oz.file("word/_rels/document.xml.rels").async("string") : "";
        check("header/footer parts are wired into the document relationships", /cvsuHeaderFirst\.xml/.test(ref) && /cvsuFooter\.xml/.test(ref) && /cvsuFooterFirst\.xml/.test(ref));
    }
    const bad = Formatter.sanitize({ size: 999, after: -5, indent: 9, headings: "evil", header: "<x>", font: "Comic Sans", cover: { on: true, title: "x".repeat(500) } });
    check("options are clamped: size, spacing, indent, unknown values", bad.size === 20 && bad.after === 0 && bad.indent === 1 && bad.headings === "left" && bad.header === "none" && bad.font === "Times New Roman" && bad.cover.title.length === 120, JSON.stringify(bad).slice(0, 160));
    const T = require("./public/templates.js");
    const badTpl = [];
    T.TYPES.forEach((t) => t.templates.forEach((x) => { const c = Formatter.sanitize(x.opts); for (const k of Object.keys(x.opts)) if (k !== "margins" && c[k] !== x.opts[k]) badTpl.push(x.id + "." + k); }));
    check("every ready-made template survives option cleaning unchanged (" + T.TYPES.reduce((n, t) => n + t.templates.length, 0) + " templates)", badTpl.length === 0, badTpl.join());
    await feat.close();

    // rate limit
    const lim = createServer({ ...base, formatsPerHour: 2 }, deps);
    await new Promise((x) => lim.server.listen(0, "127.0.0.1", x));
    const lp = lim.server.address().port;
    const codes = [];
    for (let i = 0; i < 3; i++) codes.push((await post(lp, good)).status);
    check("rate limit stops a visitor after too many files (429)", codes.join() === "201,201,429", codes.join());
    await lim.close();

    console.log(`\n${passed} passed, ${failed} failed${real ? "" : " (stand-in formatter: install dependencies to test the real one too)"}`);
    process.exit(failed ? 1 : 0);
})().catch((e) => { console.error(e); process.exit(1); });
