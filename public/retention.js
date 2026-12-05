/* retention.js - the countdown follows the SERVER clock and the server erases the file.
 * The browser only remembers the private link + delete key so you can come back within 2 hours. */
const Retention = (() => {
    const KEY = "cvsuLastFile";
    let hooks = {}, rec = null, timer = 0;

    const mem = {
        get() { try { return JSON.parse(localStorage.getItem(KEY)); } catch (e) { return null; } },
        set(v) { try { localStorage.setItem(KEY, JSON.stringify(v)); } catch (e) {} },
        clear() { try { localStorage.removeItem(KEY); } catch (e) {} }
    };
    const serverNow = () => Date.now() + rec.offset; // offset = server clock minus this device's clock

    function show(fresh) {
        hooks.show(rec, `/api/files/${encodeURIComponent(rec.id)}`, fresh);
        tick();
        clearInterval(timer);
        timer = setInterval(tick, 1000);
    }
    function tick() {
        if (!rec) return;
        const left = rec.expiresAt - serverNow();
        if (left <= 0) return end("expired");
        hooks.tick(left, rec.total);
    }
    function end(reason) {
        clearInterval(timer);
        timer = 0;
        const old = rec;
        rec = null;
        mem.clear();
        if (!old) return;
        if (reason !== "expired") { // ask the server to erase it right now (it would erase it at expiry anyway)
            fetch(`/api/files/${encodeURIComponent(old.id)}`, {
                method: "DELETE", headers: { "X-Delete-Token": old.token, "X-Requested-With": "cvsu-formatter" }, cache: "no-store"
            }).catch(() => {});
        }
        hooks.expire(reason);
    }
    function start(data) {
        rec = { ...data, offset: data.serverTime - Date.now(), total: data.expiresAt - data.serverTime };
        mem.set(rec);
        show(true);
    }
    function restore() {
        const saved = mem.get();
        if (!saved || !saved.id || !saved.token) return;
        rec = saved;
        if (rec.expiresAt - serverNow() <= 0) { rec = null; return mem.clear(); }
        if (hooks.restore) hooks.restore(rec);
        show(false);
    }
    document.addEventListener("visibilitychange", tick);
    return { on: (h) => { hooks = h; }, start, restore, remove: end };
})();
