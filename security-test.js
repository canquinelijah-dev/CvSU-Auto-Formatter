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

async function researchDocx() { // a research paper whose body paragraphs were centered by mistake, plus real title/heading/reference lines
    const W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    const p = (t, jc, style) => `<w:p><w:pPr>${style ? `<w:pStyle w:val="${style}"/>` : ""}${jc ? `<w:jc w:val="${jc}"/>` : ""}</w:pPr><w:r><w:t>${t}</w:t></w:r></w:p>`;
    const body = [
        p("THE EFFECT OF AUTOMATIC FORMATTING ON STUDENT PAPERS", "center"),
        p("Chapter 1", "center", "Heading1"),
        p("This study looks at how students prepare their manuscripts before they submit them to an adviser, and why alignment matters.", "center"),
        p("Short centered body line that ends like a sentence.", "center"),
        p("A normal left aligned paragraph that is long enough to be treated as body text by the formatter, so it should end up justified.", "left"),
        p("References", "left"),
        p("Santos, J. (2020). Formatting habits of college students. Journal of Academic Writing, 4(3), 11-24.", "center")
    ].join("");
    const z = new JSZip();
    z.file("[Content_Types].xml", '<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/></Types>');
    z.file("_rels/.rels", '<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"/>');
    z.file("word/_rels/document.xml.rels", '<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>');
    z.file("word/document.xml", `<?xml version="1.0"?><w:document xmlns:w="${W}"><w:body>${body}</w:body></w:document>`);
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

/* Progress 9: the test suite is capped at 5 tests. Each test groups the related assertions; one failed
 * assertion fails its whole test and the message says which one. */
let passed = 0, failed = 0;
function test(name, asserts) { // asserts: [[label, boolean], ...]
    const bad = asserts.filter(([, ok]) => !ok).map(([l]) => l);
    bad.length ? failed++ : passed++;
    console.log(`${bad.length ? "FAIL" : "PASS"}  ${name} (${asserts.length - bad.length}/${asserts.length} checks)${bad.length ? "\n        failed: " + bad.join("; ") : ""}`);
}
const json = (r) => { try { return JSON.parse(r.body.toString()); } catch (e) { return {}; } };

(async () => {
    const base = { quiet: true, publicDir: __dirname + "/public", jszipFile: require.resolve("jszip/dist/jszip.min.js"), maxUploadBytes: 200000 };
    const good = await docx();
    const T = require("./public/templates.js");
    const A = [];
    const xh = { "X-Requested-With": "cvsu-formatter" };
    const grabDocx = async (port, id) => { const f = await call(port, "GET", "/api/files/" + id); const z = await JSZip.loadAsync(f.body); return { z, xml: await z.file("word/document.xml").async("string") }; };

    /* ===== TEST 1: the security gate ===== */
    {
        const app = createServer({ ...base, formatsPerHour: 40 }, deps);
        await new Promise((r) => app.server.listen(0, "127.0.0.1", r));
        const port = app.server.address().port;
        const a = [];
        let r = await call(port, "GET", "/");
        a.push(["home page has CSP, nosniff, no-framing", r.status === 200 && /script-src 'self'/.test(r.headers["content-security-policy"]) && r.headers["x-content-type-options"] === "nosniff" && r.headers["x-frame-options"] === "DENY"]);
        a.push(["path traversal refused", (await call(port, "GET", "/..%2fserver.js")).status === 404 && (await call(port, "GET", "/assets/%2e%2e/server.js")).status === 404]);
        a.push(["only whitelisted files are served", (await call(port, "GET", "/package.json")).status === 404]);
        a.push(["wrong method gets 405", (await call(port, "PUT", "/api/format")).status === 405]);
        a.push(["POST without the same-site header is refused", (await call(port, "POST", "/api/format", { body: good, headers: { "Content-Type": "application/octet-stream", "Content-Length": good.length } })).status === 403]);
        a.push(["POST from another website is refused", (await post(port, good, { Origin: "https://evil.example" })).status === 403]);
        a.push(["unknown binary refused (415)", (await post(port, Buffer.concat([Buffer.from("not a docx file, padding padding padding padding padding padding"), Buffer.alloc(60, 0)]))).status === 415]);
        a.push(["macro content refused (422)", (await post(port, await docx({ "word/vbaProject.bin": "x" }))).status === 422]);
        a.push(["oversize upload refused (413)", (await post(port, Buffer.alloc(300000, 1))).status === 413]);
        a.push(["bad options refused (400)", (await post(port, good, {}, "o=not-json")).status === 400]);
        const sheet = new JSZip(); sheet.file("[Content_Types].xml", "<x/>"); sheet.file("xl/workbook.xml", "<x/>".repeat(40));
        a.push(["Excel/PowerPoint refused (415)", (await post(port, await sheet.generateAsync({ type: "nodebuffer" }), {}, "o=%7B%7D&n=a.xlsx")).status === 415]);
        await app.close();
        const lim = createServer({ ...base, formatsPerHour: 2 }, deps);
        await new Promise((x) => lim.server.listen(0, "127.0.0.1", x));
        const codes = []; for (let i = 0; i < 3; i++) codes.push((await post(lim.server.address().port, good)).status);
        a.push(["rate limit stops the 3rd file (429)", codes.join() === "201,201,429"]);
        await lim.close();
        test("1. Security gate (headers, traversal, origin, upload limits, rate limit)", a);
    }

    /* ===== TEST 2: file lifecycle: format, download, delete, auto-erase ===== */
    {
        const app = createServer({ ...base }, deps);
        await new Promise((r) => app.server.listen(0, "127.0.0.1", r));
        const port = app.server.address().port;
        const a = [];
        let r = await post(port, good);
        const out = json(r);
        a.push(["valid file accepted (201) with a 256-bit id", r.status === 201 && /^[A-Za-z0-9_-]{43}$/.test(out.id)]);
        const dl = await call(port, "GET", "/api/files/" + out.id);
        a.push(["download is an attachment, not cached, real zip", dl.status === 200 && /attachment/.test(dl.headers["content-disposition"]) && dl.headers["cache-control"] === "no-store" && dl.body[0] === 0x50]);
        a.push(["client file name is cleaned", out.name === "my paper_formatted.docx"]);
        a.push(["guessing an id gives 404", (await call(port, "GET", "/api/files/" + "A".repeat(43))).status === 404]);
        const wrong = await call(port, "DELETE", "/api/files/" + out.id, { headers: { ...xh, "X-Delete-Token": "wrong" } });
        a.push(["delete with the wrong key does nothing", wrong.status === 404 && (await call(port, "GET", "/api/files/" + out.id)).status === 200]);
        const right = await call(port, "DELETE", "/api/files/" + out.id, { headers: { ...xh, "X-Delete-Token": out.deleteToken } });
        a.push(["delete with the right key erases it", right.status === 204 && (await call(port, "GET", "/api/files/" + out.id)).status === 404 && app.store.size === 0]);
        await app.close();
        const quick = createServer({ ...base, ttlMs: 300, sweepMs: 100 }, deps);
        await new Promise((x) => quick.server.listen(0, "127.0.0.1", x));
        const made = json(await post(quick.server.address().port, good));
        await new Promise((x) => setTimeout(x, 700));
        a.push(["file is erased automatically when the timer ends", quick.store.size === 0 && (await call(quick.server.address().port, "GET", "/api/files/" + made.id)).status === 404]);
        await quick.close();
        test("2. File lifecycle (format, download, delete, auto-erase)", a);
    }

    /* ===== TEST 3 (new): Research Paper is JUSTIFIED ===== */
    {
        const a = [];
        const rp = T.TYPES.find((t) => t.id === "research");
        const notJustified = rp.templates.filter((t) => Formatter.sanitize(t.opts).align !== "justify").map((t) => t.id);
        a.push(["every Research Paper template (incl. Custom) is justified: " + (notJustified.join() || "ok"), notJustified.length === 0]);
        if (real) {
            const app = createServer({ ...base }, deps);
            await new Promise((r) => app.server.listen(0, "127.0.0.1", r));
            const port = app.server.address().port;
            for (const tpl of [rp.templates[0], rp.templates.find((t) => t.id === "rp-apa")]) {
                const r = await post(port, await researchDocx(), {}, "o=" + encodeURIComponent(JSON.stringify(tpl.opts)) + "&n=paper.docx");
                const { xml } = r.status === 201 ? await grabDocx(port, json(r).id) : { xml: "" };
                const paras = xml.split("</w:p>");
                const jcOf = (needle) => { const p = paras.find((x) => x.includes(needle)) || ""; const m = p.match(/<w:jc w:val="(\w+)"/); return m ? m[1] : "none"; };
                a.push([tpl.id + ": body paragraph that was centered is now justified", jcOf("This study looks at how students") === "both"]);
                a.push([tpl.id + ": centered line ending like a sentence is justified", jcOf("Short centered body line") === "both"]);
                a.push([tpl.id + ": left-aligned body paragraph is justified", jcOf("A normal left aligned paragraph") === "both"]);
                a.push([tpl.id + ": real title line stays centered", jcOf("THE EFFECT OF AUTOMATIC") === "center"]);
                a.push([tpl.id + ": heading stays centered", jcOf("Chapter 1") === "center"]);
                a.push([tpl.id + ": reference entry is left with hanging indent", jcOf("Santos, J.") === "left" && (tpl.opts.citation === "apa" ? /w:hanging="720"/.test(paras.find((x) => x.includes("Santos, J.")) || "") : true)]);
            }
            await app.close();
        }
        test("3. Research Paper alignment is justified (the reported bug)", a);
    }

    /* ===== TEST 4 (new): CvSU logo toggle, ON by default ===== */
    {
        const a = [];
        const off = T.TYPES.flatMap((t) => t.templates).filter((t) => Formatter.sanitize(t.opts).header === "none").map((t) => t.id);
        a.push(["every template starts with the logo ON: " + (off.join() || "ok"), off.length === 0]);
        a.push(["no options at all still gives a logo-off file by design (sanitize default is none)", Formatter.sanitize({}).header === "none"]);
        if (real) {
            const app = createServer({ ...base }, deps);
            await new Promise((r) => app.server.listen(0, "127.0.0.1", r));
            const port = app.server.address().port;
            const rpApa = T.find("research", "rp-apa").opts;
            const run = async (opts) => { const r = await post(port, good, {}, "o=" + encodeURIComponent(JSON.stringify(opts)) + "&n=p.docx"); const j = json(r); const g = r.status === 201 ? await grabDocx(port, j.id) : null; return { j, g }; };
            let { j, g } = await run(rpApa);
            a.push(["logo ON (template default): picture + header part + first-page setting in the file", !!g && j.stats.header === true && !!g.z.file("word/media/cvsuHeader.png") && !!g.z.file("word/cvsuHeaderFirst.xml") && /<w:titlePg/.test(g.xml)]);
            ({ j, g } = await run({ ...rpApa, header: "none" }));
            a.push(["logo OFF: no picture, no header part, no first-page setting", !!g && j.stats.header === false && !g.z.file("word/media/cvsuHeader.png") && !g.z.file("word/cvsuHeaderFirst.xml") && !/<w:titlePg/.test(g.xml)]);
            ({ j, g } = await run({ ...rpApa, header: "all" }));
            a.push(["logo on every page works", !!g && j.stats.header === true && !!g.z.file("word/cvsuHeaderDefault.xml")]);
            await app.close();
        }
        const idx = require("fs").readFileSync(__dirname + "/public/index.html", "utf8");
        a.push(["page has the logo checkbox (checked by default) and the disclaimer box", /id="logoOn" checked/.test(idx) && /THESE ARE NOT OFFICIAL NOR THE ACTUAL FORMATTING FOR CVSU PAPERS/.test(idx) && /Include the CvSU logo/.test(idx)]);
        test("4. CvSU logo toggle (default ON, can be turned off)", a);
    }

    /* ===== TEST 5: other file types + template/option safety ===== */
    {
        const app = createServer({ ...base }, deps);
        await new Promise((r) => app.server.listen(0, "127.0.0.1", r));
        const port = app.server.address().port;
        if (deps.probe) await deps.probe();
        const types = deps.listTypes ? deps.listTypes() : [".docx"];
        const a = [];
        const grab = async (r) => { const o = json(r); const f = await call(port, "GET", "/api/files/" + o.id); const z = await JSZip.loadAsync(f.body); return { o, xml: await z.file("word/document.xml").async("string") }; };
        let r = await post(port, Buffer.from("CHAPTER 1\n\nThis is the first paragraph of a plain text file.\nIt wraps onto a second line.\n\nReferences\n\nSantos, J. (2020). A title. Journal."), {}, "o=%7B%7D&n=notes.txt");
        let g = r.status === 201 ? await grab(r) : null;
        a.push([".txt converted and formatted", !!g && g.o.source === "txt" && /first paragraph of a plain text file\. It wraps/.test(g.xml) && /w:pgMar/.test(g.xml)]);
        r = await post(port, Buffer.from("# Title\n\nSome **bold** text with a [link](http://x.y).\n\n- one\n- two"), {}, "o=%7B%7D&n=readme.md");
        g = r.status === 201 ? await grab(r) : null;
        a.push([".md converted (marks removed, headings kept)", !!g && g.o.source === "md" && /Heading1/.test(g.xml) && /Some bold text with a link\./.test(g.xml) && !/\*\*/.test(g.xml)]);
        r = await post(port, await odt(["First paragraph from ODT.", "Second   paragraph."]), {}, "o=%7B%7D&n=a.odt");
        g = r.status === 201 ? await grab(r) : null;
        a.push([".odt converted", !!g && g.o.source === "odt" && /First paragraph from ODT\./.test(g.xml)]);
        if (types.includes(".pdf")) {
            r = await post(port, miniPdf(["Hello from a PDF file. This line is long enough to be body text.", "Second line continues the same paragraph here."]), {}, "o=%7B%7D&n=a.pdf");
            g = r.status === 201 ? await grab(r) : null;
            a.push([".pdf text extracted", !!g && g.o.source === "pdf" && /Hello from a PDF file\./.test(g.xml)]);
            a.push(["PDF without real text refused (422)", (await post(port, miniPdf(["x"]), {}, "o=%7B%7D&n=blank.pdf")).status === 422]);
        }
        a.push(["binary junk refused (415)", (await post(port, Buffer.from([...Array(400).keys()].map((i) => i % 256)), {}, "o=%7B%7D&n=a.bin")).status === 415]);
        const filesBefore = app.store.size;
        const exBody = Buffer.from("CHAPTER 1\n\nHello there. This is a paragraph.");
        const ex = await call(port, "POST", "/api/extract?n=a.txt", { body: exBody, headers: { "Content-Type": "application/octet-stream", "Content-Length": exBody.length, ...xh } });
        a.push(["preview endpoint reads text and stores nothing", ex.status === 200 && Array.isArray(json(ex).paras) && app.store.size === filesBefore]);
        const bad = Formatter.sanitize({ size: 999, after: -5, indent: 9, headings: "evil", header: "<x>", font: "Comic Sans", cover: { on: true, title: "x".repeat(500) } });
        a.push(["options are clamped (size, indent, unknown values, long text)", bad.size === 20 && bad.after === 0 && bad.indent === 1 && bad.headings === "left" && bad.header === "none" && bad.font === "Times New Roman" && bad.cover.title.length === 120]);
        const badTpl = [];
        T.TYPES.forEach((t) => t.templates.forEach((x) => { const c = Formatter.sanitize(x.opts); for (const k of Object.keys(x.opts)) if (k !== "margins" && c[k] !== x.opts[k]) badTpl.push(x.id + "." + k); }));
        a.push(["all " + T.TYPES.reduce((n, t) => n + t.templates.length, 0) + " templates survive option cleaning unchanged " + badTpl.join(), badTpl.length === 0]);
        await app.close();
        test("5. Other file types and template safety", a);
    }

    console.log(`\n${passed} of ${passed + failed} tests passed${real ? "" : " (stand-in formatter: install dependencies to run every check)"}`);
    process.exit(failed ? 1 : 0);
})().catch((e) => { console.error(e); process.exit(1); });
