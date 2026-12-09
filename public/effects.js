/* effects.js (progress 8) - the "lively" layer: mouse spotlight, nav highlight, scroll reveal.
 * Everything here is decoration: the site works the same if this file fails to load. */
(function () {
    "use strict";
    document.documentElement.classList.add("js");
    document.addEventListener("DOMContentLoaded", function () {
        var reduce = window.matchMedia && window.matchMedia("(prefers-reduced-motion: reduce)").matches;

        // mouse spotlight follows the pointer (set through the style object, which the site's security policy allows)
        var root = document.documentElement, raf = 0, mx = 50, my = 30;
        if (!reduce) {
            window.addEventListener("pointermove", function (e) {
                mx = (e.clientX / window.innerWidth) * 100; my = (e.clientY / window.innerHeight) * 100;
                if (!raf) raf = requestAnimationFrame(function () { raf = 0; root.style.setProperty("--mx", mx + "%"); root.style.setProperty("--my", my + "%"); });
            }, { passive: true });
        }

        // scroll reveal
        var items = document.querySelectorAll(".reveal");
        if ("IntersectionObserver" in window && !reduce) {
            var io = new IntersectionObserver(function (entries) {
                entries.forEach(function (en) { if (en.isIntersecting) { en.target.classList.add("in"); io.unobserve(en.target); } });
            }, { threshold: 0.12, rootMargin: "0px 0px -6% 0px" });
            items.forEach(function (n) { io.observe(n); });
        } else items.forEach(function (n) { n.classList.add("in"); });

        // highlight the nav link of the section on screen
        var links = {};
        document.querySelectorAll("[data-nav]").forEach(function (a) { links[a.getAttribute("data-nav")] = a; });
        var ids = ["top", "how", "formatter", "privacy"].filter(function (id) { return document.getElementById(id); });
        function setActive(id) { for (var k in links) { if (k === id) links[k].setAttribute("aria-current", "true"); else links[k].removeAttribute("aria-current"); } }
        setActive("top");
        function onScroll() {
            var y = window.scrollY + window.innerHeight * 0.32, current = "top";
            ids.forEach(function (id) { var n = document.getElementById(id); if (n && n.getBoundingClientRect().top + window.scrollY <= y) current = id; });
            if (window.innerHeight + window.scrollY >= document.body.scrollHeight - 4) current = ids[ids.length - 1];
            setActive(current);
        }
        window.addEventListener("scroll", onScroll, { passive: true });
        onScroll();

        // template count on the hero chip
        var c = document.getElementById("statTemplates");
        if (c && window.CvsuTemplates) c.textContent = window.CvsuTemplates.TYPES.reduce(function (n, t) { return n + t.templates.length - 1; }, 0);
    });
})();
