"use strict";
/* CvSU Auto Formatter - server (progress 8)
 *
 * Design goals
 *  - Nothing is written to disk and there is no database: files live in memory and vanish on restart.
 *  - A formatted file is reachable only through a random 256-bit link (no lists, no search, no sequential ids).
 *  - Every file is erased FILE_TTL_MINUTES (default 120) after it was MADE, whether or not it was downloaded.
 *  - Only the Node standard library plus two small packages (jszip, @xmldom/xmldom).
 */
const http = require("http");
const crypto = require("crypto");
const fs = require("fs");
const path = require("path");

const DEFAULTS = {
    host: process.env.HOST || "0.0.0.0",              // all interfaces (required on Render); set HOST=127.0.0.1 to stay local-only
    port: Number(process.env.PORT) || 3000,
    ttlMs: (Number(process.env.FILE_TTL_MINUTES) || 120) * 60 * 1000,
    trustProxy: process.env.TRUST_PROXY === "1",     // only set when a proxy you control sits in front
    behindHttps: process.env.BEHIND_HTTPS === "1",   // adds the HSTS header
    publicDir: path.join(__dirname, "public"),
    googleFonts: process.env.GOOGLE_FONTS !== "0",   // lets the page load its two Google fonts; set GOOGLE_FONTS=0 to stay 100% self-hosted
    jszipFile: null,                                  // path to jszip.min.js, served to the browser from our own site
    maxUploadBytes: 10 * 1024 * 1024,
    maxFiles: 300,                                    // stored results at once
    maxTotalBytes: 400 * 1024 * 1024,
    maxZipEntries: 3000,
    maxEntryBytes: 30 * 1024 * 1024,
    maxUnzippedBytes: 80 * 1024 * 1024,               // zip-bomb guard
    formatsPerHour: 20,                               // per visitor
    extractsPerHour: 120,                             // live-preview reads of PDF/ODT/... per visitor
    downloadsPerMinute: 60,
    requestsPerMinute: 240,
    maxPdfPages: 150,
    maxJobs: 3,                                       // formats running at the same time
    jobTimeoutMs: 30000,
    sweepMs: 30 * 1000,
    quiet: false
};

// every file under public/ is served (read once at start). Anything else is a 404.
const MIME = {
    ".html": "text/html; charset=utf-8", ".css": "text/css; charset=utf-8", ".js": "text/javascript; charset=utf-8",
    ".png": "image/png", ".jpg": "image/jpeg", ".jpeg": "image/jpeg", ".webp": "image/webp",
    ".svg": "image/svg+xml", ".ico": "image/x-icon", ".woff2": "font/woff2", ".txt": "text/plain; charset=utf-8"
};
function loadPublic(dir) {
    const out = {};
    (function walk(d, prefix) {
        for (const ent of fs.readdirSync(d, { withFileTypes: true })) {
            if (ent.name.startsWith(".")) continue;
            const full = path.join(d, ent.name), route = prefix + ent.name;
            if (ent.isDirectory()) { walk(full, route + "/"); continue; }
            const type = MIME[path.extname(ent.name).toLowerCase()];
            if (!type) continue;
            const isAsset = /^\/assets\//.test("/" + route);
            out["/" + route] = { body: fs.readFileSync(full), type, cache: isAsset ? "public, max-age=3600" : "no-cache" };
        }
    })(dir, "");
    if (out["/index.html"]) out["/"] = out["/index.html"];
    return out;
}
const ID_RE = /^[A-Za-z0-9_-]{43}$/; // base64url of 32 random bytes
const DOCX_MIME = "application/vnd.openxmlformats-officedocument.wordprocessingml.document";

class HttpError extends Error {
    constructor(status, message, headers) { super(message); this.status = status; this.headers = headers || {}; }
}

function createServer(userCfg, deps) {
    const cfg = { ...DEFAULTS, ...userCfg };
    const { JSZip, formatDocx, sanitize } = deps;
    const extractText = deps.extractText || (async () => []);
    const toDocx = deps.toDocx || (async (buf) => ({ docx: buf, source: "docx", converted: false })); // turns PDF, txt, ... into .docx
    const listTypes = deps.listTypes || (() => [".docx"]);
    const store = new Map();                  // id -> { buf, name, exp, tokenHash }
    const limits = { format: new Map(), extract: new Map(), download: new Map(), any: new Map() };
    const salt = crypto.randomBytes(8).toString("hex"); // so logged visitor tags can't be linked across restarts
    let totalBytes = 0, activeJobs = 0;

    const log = (...a) => { if (!cfg.quiet) console.log(new Date().toISOString(), ...a); };

    /* ---------- static files are read once at start: no file system access while serving ---------- */
    const files = loadPublic(cfg.publicDir);
    if (cfg.jszipFile) files["/vendor/jszip.min.js"] = { body: fs.readFileSync(cfg.jszipFile), type: "text/javascript; charset=utf-8", cache: "no-cache" };

    /* ---------- helpers ---------- */
    function clientIp(req) {
        if (cfg.trustProxy) {
            const xff = String(req.headers["x-forwarded-for"] || "").split(",");
            const last = xff[xff.length - 1].trim(); // the entry our own proxy appended; earlier ones can be forged
            if (last) return last;
        }
        return req.socket.remoteAddress || "unknown";
    }
    const tag = (ip) => crypto.createHash("sha256").update(salt + ip).digest("hex").slice(0, 8);

    function allow(map, ip, limit, windowMs) {
        const now = Date.now();
        let e = map.get(ip);
        if (!e || e.reset <= now) { e = { n: 0, reset: now + windowMs }; map.set(ip, e); }
        e.n++;
        return e.n <= limit;
    }

    function securityHeaders(res) {
        res.setHeader("Content-Security-Policy",
            "default-src 'none'; script-src 'self'; img-src 'self' data:; " +
            (cfg.googleFonts ? "style-src 'self' https://fonts.googleapis.com; font-src 'self' https://fonts.gstatic.com; " : "style-src 'self'; font-src 'self'; ") +
            "connect-src 'self'; form-action 'self'; base-uri 'none'; object-src 'none'; frame-ancestors 'none'");
        res.setHeader("X-Content-Type-Options", "nosniff");
        res.setHeader("Referrer-Policy", "no-referrer");
        res.setHeader("X-Frame-Options", "DENY");
        res.setHeader("Cross-Origin-Opener-Policy", "same-origin");
        res.setHeader("Cross-Origin-Resource-Policy", "same-origin");
        res.setHeader("Permissions-Policy", "camera=(), microphone=(), geolocation=(), payment=()");
        res.setHeader("X-Robots-Tag", "noindex, nofollow");
        if (cfg.behindHttps) res.setHeader("Strict-Transport-Security", "max-age=31536000; includeSubDomains");
    }
    function send(res, status, body, headers) {
        res.writeHead(status, { "Cache-Control": "no-store", ...headers });
        res.end(body);
    }
    const sendJson = (res, status, obj, headers) => send(res, status, JSON.stringify(obj), { "Content-Type": "application/json; charset=utf-8", ...headers });

    // The browser sends Origin on cross-site requests; refuse anything that is not our own site.
    // The custom header also forces a CORS preflight, which we never approve.
    function checkSameSite(req) {
        const origin = req.headers.origin;
        if (origin) {
            let host;
            try { host = new URL(origin).host; } catch (e) { throw new HttpError(403, "Forbidden."); }
            if (host !== req.headers.host) throw new HttpError(403, "Forbidden.");
        }
        if (req.headers["x-requested-with"] !== "cvsu-formatter") throw new HttpError(403, "Forbidden.");
    }

    function readBody(req, max) {
        const len = Number(req.headers["content-length"]);
        if (req.headers["transfer-encoding"] || !Number.isInteger(len) || len < 0) throw new HttpError(411, "Content-Length is required.");
        if (len > max) throw new HttpError(413, `File is too large. Maximum size is ${Math.floor(max / 1048576)} MB.`);
        return new Promise((resolve, reject) => {
            const chunks = [];
            let n = 0;
            req.on("data", (c) => {
                n += c.length;
                if (n > len || n > max) { req.destroy(); return reject(new HttpError(413, "File is too large.")); } // body longer than declared
                chunks.push(c);
            });
            req.on("end", () => (n === len ? resolve(Buffer.concat(chunks, n)) : reject(new HttpError(400, "Incomplete upload."))));
            req.on("error", () => reject(new HttpError(400, "Upload failed.")));
        });
    }

    const safeName = (raw) => {
        const base = String(raw || "paper").replace(/\.(docx|pdf|txt|md|markdown|odt|rtf|doc)$/i, "").replace(/[^A-Za-z0-9._ -]+/g, "_").replace(/^[._ -]+/, "").trim().slice(0, 60);
        return (base || "paper") + "_formatted.docx";
    };

    /* ---------- checking the upload BEFORE anything parses it ---------- */
    async function validateDocx(buf) {
        if (buf.length < 100 || buf[0] !== 0x50 || buf[1] !== 0x4b || buf[2] !== 0x03 || buf[3] !== 0x04) {
            throw new HttpError(415, "This is not a Word (.docx) file.");
        }
        let zip;
        try { zip = await JSZip.loadAsync(buf); } catch (e) { throw new HttpError(415, "This is not a valid Word (.docx) file."); }
        const entries = Object.values(zip.files);
        if (entries.length > cfg.maxZipEntries) throw new HttpError(422, "This document has too many parts.");
        let total = 0;
        for (const f of entries) {
            const size = (f._data && f._data.uncompressedSize) || 0;
            if (size > cfg.maxEntryBytes) throw new HttpError(422, "This document contains a part that is too large.");
            total += size;
            if (/(^|\/)vbaProject\.bin$/i.test(f.name) || /^word\/activeX\//i.test(f.name)) {
                throw new HttpError(422, "Documents with macros or ActiveX content are not accepted.");
            }
            if (f.name.includes("..") || f.name.startsWith("/") || f.name.includes("\\")) throw new HttpError(422, "Invalid file structure.");
        }
        if (total > cfg.maxUnzippedBytes) throw new HttpError(422, "This document is too large once unpacked.");
        if (!zip.file("[Content_Types].xml") || !zip.file("word/document.xml")) throw new HttpError(415, "This is not a valid Word (.docx) file.");
        const ct = await zip.file("[Content_Types].xml").async("string");
        if (/macroEnabled/i.test(ct)) throw new HttpError(422, "Macro-enabled documents are not accepted.");
    }

    /* ---------- storage with a hard expiry ---------- */
    function purge(id) {
        const r = store.get(id);
        if (!r) return false;
        r.buf.fill(0);                    // overwrite the bytes before letting go of them
        totalBytes -= r.buf.length;
        store.delete(id);
        return true;
    }
    function sweep() {
        const now = Date.now();
        let removed = 0;
        for (const [id, r] of store) if (r.exp <= now) { purge(id); removed++; }
        for (const m of Object.values(limits)) for (const [k, e] of m) if (e.reset <= now) m.delete(k);
        if (removed) log(`sweep: erased ${removed} expired file(s), ${store.size} left`);
    }
    const sweeper = setInterval(sweep, cfg.sweepMs);
    sweeper.unref();

    /* ---------- routes ---------- */
    async function handleFormat(req, res, url, ip) {
        checkSameSite(req);
        if (!allow(limits.format, ip, cfg.formatsPerHour, 3600000)) throw new HttpError(429, "Too many files formatted. Please try again later.", { "Retry-After": "600" });
        if (String(req.headers["content-type"] || "").split(";")[0].trim() !== "application/octet-stream") throw new HttpError(415, "Unsupported content type.");

        const rawOpts = url.searchParams.get("o") || "{}";
        if (rawOpts.length > 3000) throw new HttpError(400, "Invalid options.");
        let opts;
        try { opts = sanitize(JSON.parse(rawOpts)); } catch (e) { throw new HttpError(400, "Invalid options."); }

        if (store.size >= cfg.maxFiles) throw new HttpError(503, "The server is busy. Please try again in a few minutes.", { "Retry-After": "120" });
        if (activeJobs >= cfg.maxJobs) throw new HttpError(503, "The server is busy. Please try again in a moment.", { "Retry-After": "10" });

        activeJobs++;
        const started = Date.now();
        try {
            const raw = await readBody(req, cfg.maxUploadBytes);
            const inSize = raw.length;
            const name = url.searchParams.get("n") || "";
            let timer, conv;
            // converting + validating + formatting all share one time limit
            const result = await Promise.race([
                (async () => {
                    conv = await toDocx(raw, name);
                    await validateDocx(conv.docx);
                    return formatDocx(conv.docx, opts);
                })(),
                new Promise((_, rej) => { timer = setTimeout(() => rej(new HttpError(504, "Formatting took too long.")), cfg.jobTimeoutMs); })
            ]).finally(() => clearTimeout(timer));
            raw.fill(0); // the original upload is no longer needed
            if (conv && conv.docx !== raw) conv.docx.fill(0);

            if (totalBytes + result.data.length > cfg.maxTotalBytes) throw new HttpError(503, "The server is busy. Please try again in a few minutes.", { "Retry-After": "120" });
            const id = crypto.randomBytes(32).toString("base64url");
            const deleteToken = crypto.randomBytes(24).toString("base64url");
            const rec = {
                buf: result.data, name: safeName(name), exp: Date.now() + cfg.ttlMs,
                tokenHash: crypto.createHash("sha256").update(deleteToken).digest()
            };
            store.set(id, rec);
            totalBytes += rec.buf.length;
            log(`format ok visitor=${tag(ip)} in=${inSize}B out=${rec.buf.length}B ${Date.now() - started}ms`); // never log names or ids
            sendJson(res, 201, { id, deleteToken, name: rec.name, expiresAt: rec.exp, serverTime: Date.now(), size: rec.buf.length, stats: result.stats, source: conv.source, converted: conv.converted });
        } finally {
            activeJobs--;
        }
    }

    // Live preview for formats the browser cannot read itself (PDF, ODT, DOC, RTF): returns the text only. Nothing is stored.
    async function handleExtract(req, res, url, ip) {
        checkSameSite(req);
        if (!allow(limits.extract, ip, cfg.extractsPerHour, 3600000)) throw new HttpError(429, "Too many previews. Please try again later.", { "Retry-After": "600" });
        if (String(req.headers["content-type"] || "").split(";")[0].trim() !== "application/octet-stream") throw new HttpError(415, "Unsupported content type.");
        if (activeJobs >= cfg.maxJobs) throw new HttpError(503, "The server is busy. Please try again in a moment.", { "Retry-After": "10" });
        activeJobs++;
        try {
            const raw = await readBody(req, cfg.maxUploadBytes);
            const name = url.searchParams.get("n") || "";
            let timer, conv, paras;
            await Promise.race([
                (async () => {
                    conv = await toDocx(raw, name);
                    await validateDocx(conv.docx);
                    paras = await extractText(conv.docx);
                })(),
                new Promise((_, rej) => { timer = setTimeout(() => rej(new HttpError(504, "Reading the file took too long.")), cfg.jobTimeoutMs); })
            ]).finally(() => clearTimeout(timer));
            raw.fill(0);
            if (conv && conv.docx !== raw) conv.docx.fill(0);
            sendJson(res, 200, { paras, source: conv.source, converted: conv.converted });
        } finally {
            activeJobs--;
        }
    }

    function handleDownload(req, res, id, ip) {
        if (!allow(limits.download, ip, cfg.downloadsPerMinute, 60000)) throw new HttpError(429, "Too many requests.", { "Retry-After": "30" });
        const r = ID_RE.test(id) ? store.get(id) : null;
        if (!r || r.exp <= Date.now()) { if (r) purge(id); throw new HttpError(404, "File not found or already erased."); }
        const ascii = r.name.replace(/[^A-Za-z0-9._-]+/g, "_");
        send(res, 200, r.buf, {
            "Content-Type": DOCX_MIME,
            "Content-Length": r.buf.length,
            "Content-Disposition": `attachment; filename="${ascii}"; filename*=UTF-8''${encodeURIComponent(r.name)}`
        });
    }

    function handleDelete(req, res, id, ip) {
        checkSameSite(req);
        if (!allow(limits.download, ip, cfg.downloadsPerMinute, 60000)) throw new HttpError(429, "Too many requests.", { "Retry-After": "30" });
        const r = ID_RE.test(id) ? store.get(id) : null;
        const given = crypto.createHash("sha256").update(String(req.headers["x-delete-token"] || "")).digest();
        // same answer for "wrong token" and "no such file", so ids can't be probed
        if (!r || !crypto.timingSafeEqual(given, r.tokenHash)) throw new HttpError(404, "File not found or already erased.");
        purge(id);
        send(res, 204);
    }

    async function route(req, res) {
        const ip = clientIp(req);
        const url = new URL(req.url, "http://localhost");
        const p = url.pathname;
        if (!allow(limits.any, ip, cfg.requestsPerMinute, 60000)) throw new HttpError(429, "Too many requests.", { "Retry-After": "30" });

        if (Object.prototype.hasOwnProperty.call(files, p)) {
            if (req.method !== "GET" && req.method !== "HEAD") throw new HttpError(405, "Method not allowed.", { Allow: "GET, HEAD" });
            return send(res, 200, req.method === "HEAD" ? undefined : files[p].body, { "Content-Type": files[p].type, "Cache-Control": files[p].cache });
        }
        if (p === "/api/capabilities") {
            if (req.method !== "GET") throw new HttpError(405, "Method not allowed.", { Allow: "GET" });
            return sendJson(res, 200, { extensions: listTypes(), maxUploadMb: Math.floor(cfg.maxUploadBytes / 1048576) });
        }
        if (p === "/api/format") {
            if (req.method !== "POST") throw new HttpError(405, "Method not allowed.", { Allow: "POST" });
            return handleFormat(req, res, url, ip);
        }
        if (p === "/api/extract") {
            if (req.method !== "POST") throw new HttpError(405, "Method not allowed.", { Allow: "POST" });
            return handleExtract(req, res, url, ip);
        }
        const m = /^\/api\/files\/([^/]+)$/.exec(p);
        if (m) {
            if (req.method === "GET") return handleDownload(req, res, m[1], ip);
            if (req.method === "DELETE") return handleDelete(req, res, m[1], ip);
            throw new HttpError(405, "Method not allowed.", { Allow: "GET, DELETE" });
        }
        throw new HttpError(404, "Not found.");
    }

    const server = http.createServer((req, res) => {
        securityHeaders(res);
        route(req, res).catch((err) => {
            if (res.headersSent) return res.end();
            if (err instanceof HttpError || (err && err.expose)) return sendJson(res, err.status, { error: err.message }, err.headers);
            log("unexpected error:", err && err.message); // details stay in the log, never in the response
            sendJson(res, 500, { error: "Something went wrong." });
        });
    });
    server.headersTimeout = 15000;
    server.requestTimeout = 30000;
    server.keepAliveTimeout = 5000;
    server.maxHeadersCount = 60;
    server.on("clientError", (err, socket) => socket.destroy());

    function close() {
        clearInterval(sweeper);
        for (const id of Array.from(store.keys())) purge(id); // erase everything on shutdown
        return new Promise((r) => server.close(r));
    }
    return { server, store, sweep, close, config: cfg };
}

/* ---------- the real formatter: jszip + xmldom + the same formatter.js the browser uses ---------- */
function findSoffice() {
    const found = [process.env.SOFFICE_PATH, "/usr/bin/soffice", "/usr/local/bin/soffice", "/opt/libreoffice/program/soffice",
        "/Applications/LibreOffice.app/Contents/MacOS/soffice"].filter(Boolean).find((p) => fs.existsSync(p));
    return found || null;
}

function realDeps() {
    const JSZip = require("jszip");
    const { DOMParser, XMLSerializer } = require("@xmldom/xmldom");
    const Formatter = require("./public/formatter.js");
    const fail = () => { throw new Error("XML error"); };
    const xml = {
        JSZip, outputType: "nodebuffer",
        parse: (s) => new DOMParser({ onError: (lvl) => { if (lvl !== "warning") fail(); }, errorHandler: { warning() {}, error: fail, fatalError: fail } }).parseFromString(s, "text/xml"),
        serialize: (d) => new XMLSerializer().serializeToString(d)
    };
    const { createConverter } = require("./convert.js");
    const converter = createConverter({ JSZip, parse: xml.parse }, { soffice: process.env.ENABLE_LIBREOFFICE === "1" ? findSoffice() : null });
    // the CvSU header picture that goes into the Word file (width/height are read from the PNG itself)
    let header = null;
    try {
        const bytes = fs.readFileSync(path.join(__dirname, "public", "assets", "cvsu-header.png"));
        if (bytes.toString("latin1", 1, 4) === "PNG") header = { bytes, w: bytes.readUInt32BE(16), h: bytes.readUInt32BE(20) };
    } catch (e) { header = null; }
    return {
        JSZip, sanitize: Formatter.sanitize,
        extractText: (buf) => Formatter.extractText(buf, xml, 400),
        formatDocx: async (buf, opts) => {
            const r = await Formatter.format(buf, opts, { ...xml, header });
            return { data: Buffer.from(r.data), stats: r.stats };
        },
        toDocx: (buf, name) => converter.toDocx(buf, name),
        listTypes: () => converter.extensions(),
        probe: () => converter.probe()
    };
}

module.exports = { createServer, realDeps, DEFAULTS };

if (require.main === module) {
    const deps = realDeps();
    const app = createServer({ jszipFile: require.resolve("jszip/dist/jszip.min.js") }, deps);
    deps.probe().then((caps) => {
        app.server.listen(app.config.port, app.config.host, () => {
            console.log(`CvSU Auto Formatter running at http://${app.config.host}:${app.config.port} (files erased after ${app.config.ttlMs / 60000} min)`);
            console.log(`Accepted types: ${deps.listTypes().join(" ")}${caps.pdf ? "" : "  (PDF off: needs Node 22.13+ and pdfjs-dist)"}`);
        });
    });
    const stop = () => app.close().then(() => process.exit(0));
    process.on("SIGINT", stop);
    process.on("SIGTERM", stop);
    process.on("unhandledRejection", (e) => console.error("unhandled rejection:", e && e.message));
}
