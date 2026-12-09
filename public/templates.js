/* templates.js
 * The ready-made formatting templates. Each document type has several templates; picking one fills in
 * every formatting option (the student can still change any of them afterwards).
 *
 * IMPORTANT: these are sensible STARTING POINTS based on common academic styles (APA, MLA, Chicago, IEEE)
 * and typical CvSU manuscript layouts. If your college or adviser publishes an official manual, edit the
 * numbers below. Every field is checked by DocxFormatter.sanitize() on the server, so a typo here can
 * never break the formatter.
 *
 * Fields: paper (short | a4 | long), font, size (pt), spacing (1-3), after (pt after each paragraph),
 *         indent (first-line, inches), align, headings (left | center | center-caps),
 *         pageNumbers (none | bottom-center | bottom-right | top-right), citation (none | apa | mla | chicago | ieee),
 *         header (CvSU picture: none | first | all), margins {top,bottom,left,right} in inches.
 */
(function (root, factory) {
    if (typeof module === "object" && module.exports) module.exports = factory();
    else root.CvsuTemplates = factory();
})(typeof self !== "undefined" ? self : this, function () {
    "use strict";

    const COLLEGES = [
        ["CAFENR", "College of Agriculture, Food, Environment and Natural Resources"],
        ["CAS", "College of Arts and Sciences"],
        ["CCJ", "College of Criminal Justice"],
        ["CEMDS", "College of Economics, Management and Development Studies"],
        ["CED", "College of Education"],
        ["CEIT", "College of Engineering and Information Technology"],
        ["CON", "College of Nursing"],
        ["CSPEAR", "College of Sports, Physical Education and Recreation"],
        ["CVMBS", "College of Veterinary Medicine and Biomedical Sciences"],
        ["COM", "College of Medicine"],
        ["CTHM", "College of Tourism and Hospitality Management"],
        ["GS-OLC", "Graduate School and Open Learning College"],
        ["DSDA", "Don Severino delas Alas Campus (Indang)"]
    ];

    // reasonable starting values; each template overrides what it needs
    const BASE = {
        paper: "short", font: "Times New Roman", size: 12, spacing: 2, after: 0, indent: 0.5, align: "left",
        headings: "center", pageNumbers: "bottom-center", citation: "apa", header: "first", // header "first" = the CvSU logo is ON by default
        margins: { top: 1, bottom: 1, left: 1, right: 1 }
    };
    const T = (id, name, blurb, o) => ({ id, name, blurb, opts: { ...BASE, ...o, margins: { ...BASE.margins, ...(o.margins || {}) } } });
    const book = { top: 1, bottom: 1, left: 1.5, right: 1 }; // wider left margin for binding

    const TYPES = [
        {
            id: "thesis", label: "Thesis / Dissertation", badge: "TH", desc: "Full manuscript with chapters",
            templates: [
                T("th-standard", "CvSU Standard Manuscript", "Long bond, double-spaced, wide binding margin.", { paper: "long", align: "justify", headings: "center-caps", margins: book }),
                T("th-a4", "A4 Manuscript", "Same layout on A4 paper.", { paper: "a4", align: "justify", headings: "center-caps", margins: book }),
                T("th-compact", "Compact (1.5 spacing)", "Fewer pages: 1.5 spacing on short bond.", { spacing: 1.5, after: 6, align: "justify", headings: "center-caps", margins: book }),
                T("th-modern", "Modern Sans (Arial 11)", "Clean Arial look, 1.5 spacing, A4.", { paper: "a4", font: "Arial", size: 11, spacing: 1.5, after: 6, indent: 0, headings: "left", margins: book })
            ]
        },
        {
            id: "research", label: "Research Paper", badge: "RP", desc: "Journal-style or class research",
            templates: [
                T("rp-cvsu", "CvSU Departmental", "A4, 1.5 spacing, justified, CvSU header on page 1.", { paper: "a4", spacing: 1.5, after: 6, align: "justify", margins: { top: 1, bottom: 1, left: 1.25, right: 1 } }),
                T("rp-apa", "APA 7th Student Paper", "Times 12, double, justified, page number top-right.", { align: "justify", pageNumbers: "top-right" }),
                T("rp-mla", "MLA 9th", "Double-spaced, justified, left headings, page number top-right.", { align: "justify", pageNumbers: "top-right", headings: "left", citation: "mla" }),
                T("rp-chicago", "Chicago / Turabian", "Double-spaced, justified, centered capital headings.", { align: "justify", headings: "center-caps", citation: "chicago" }),
                T("rp-ieee", "IEEE Style (single column)", "Times 10, single-spaced, justified, narrow margins.", { size: 10, spacing: 1, after: 6, indent: 0, align: "justify", headings: "center-caps", citation: "ieee", margins: { top: 0.75, bottom: 0.75, left: 0.75, right: 0.75 } })
            ]
        },
        {
            id: "capstone", label: "Capstone / Technical Doc", badge: "CP", desc: "Capstone documentation and proposals",
            templates: [
                T("cp-standard", "Capstone Documentation", "Long bond, double-spaced, justified.", { paper: "long", align: "justify", headings: "center-caps", margins: book }),
                T("cp-technical", "Technical Document (Arial 11)", "A4, 1.5 spacing, left-aligned, IEEE references.", { paper: "a4", font: "Arial", size: 11, spacing: 1.5, after: 6, indent: 0, headings: "left", citation: "ieee", margins: book }),
                T("cp-ieee", "IEEE Paper Format", "Times 10, single-spaced, justified, narrow margins.", { size: 10, spacing: 1, after: 6, indent: 0, align: "justify", headings: "center-caps", citation: "ieee", margins: { top: 0.75, bottom: 0.75, left: 0.75, right: 0.75 } }),
                T("cp-proposal", "Proposal / Defense Draft", "Cambria 12, 1.5 spacing, short bond.", { font: "Cambria", spacing: 1.5, after: 6, align: "justify", headings: "left" })
            ]
        },
        {
            id: "case", label: "Case Study", badge: "CS", desc: "Clinical, business or field cases",
            templates: [
                T("cs-apa", "APA Case Study", "Double-spaced APA, page number top-right.", { pageNumbers: "top-right" }),
                T("cs-narrative", "Narrative Case (1.5)", "Georgia 11, 1.5 spacing, readable on screen.", { font: "Georgia", size: 11, spacing: 1.5, after: 6, align: "justify", headings: "left" }),
                T("cs-clinical", "Clinical / Nursing Case", "Arial 11, 1.15 spacing, CvSU header on page 1.", { font: "Arial", size: 11, spacing: 1.15, after: 8, indent: 0, headings: "left", margins: { top: 1, bottom: 1, left: 1.25, right: 1 } })
            ]
        },
        {
            id: "lab", label: "Laboratory Report", badge: "LR", desc: "Experiments and lab activities",
            templates: [
                T("lb-standard", "Standard Lab Report", "Arial 11, 1.5 spacing, page number bottom-right.", { font: "Arial", size: 11, spacing: 1.5, after: 6, indent: 0, headings: "left", pageNumbers: "bottom-right", citation: "ieee" }),
                T("lb-single", "Single-spaced Compact", "Times 11, single-spaced, justified.", { size: 11, spacing: 1, after: 6, indent: 0, align: "justify", headings: "left", citation: "ieee" }),
                T("lb-formal", "Formal (APA)", "Times 12, double-spaced, APA style.", { pageNumbers: "top-right" })
            ]
        },
        {
            id: "practicum", label: "Practicum / OJT Report", badge: "OJT", desc: "On-the-job training and narrative reports",
            templates: [
                T("oj-standard", "OJT Report (Standard)", "Long bond, double-spaced, binding margin.", { paper: "long", align: "justify", headings: "center-caps", margins: book }),
                T("oj-narrative", "Weekly Narrative (1.5)", "Arial 11, 1.5 spacing, easy to read.", { font: "Arial", size: 11, spacing: 1.5, after: 6, indent: 0, headings: "left" }),
                T("oj-compact", "Compact (1.15)", "Times 12, 1.15 spacing, space between paragraphs.", { spacing: 1.15, after: 8, indent: 0, align: "justify", headings: "left" })
            ]
        },
        {
            id: "term", label: "Term Paper / Essay", badge: "TP", desc: "Essays and term papers",
            templates: [
                T("tp-essay", "Classic Essay (Double)", "Times 12, double-spaced, page number bottom-center.", { headings: "left", citation: "mla" }),
                T("tp-term", "Term Paper (1.5)", "1.5 spacing, justified, CvSU header on page 1.", { spacing: 1.5, after: 6, align: "justify" }),
                T("tp-review", "Single-spaced Review", "Calibri 11, 1.15 spacing, block paragraphs.", { font: "Calibri", size: 11, spacing: 1.15, after: 8, indent: 0, headings: "left" })
            ]
        },
        {
            id: "activity", label: "Activity / Reaction Paper", badge: "ACT", desc: "Short class requirements",
            templates: [
                T("ac-quick", "Quick Activity Sheet", "Arial 11, 1.15 spacing, no page numbers.", { font: "Arial", size: 11, spacing: 1.15, after: 8, indent: 0, headings: "left", pageNumbers: "none", citation: "none" }),
                T("ac-reaction", "Reaction Paper", "Times 12, 1.5 spacing, justified.", { spacing: 1.5, after: 6, align: "justify", headings: "left", citation: "none" }),
                T("ac-plain", "Plain Single-spaced", "Calibri 12, single-spaced, left-aligned.", { font: "Calibri", spacing: 1, after: 8, indent: 0, headings: "left", pageNumbers: "none", citation: "none" })
            ]
        }
    ];

    // every type also gets a "Custom" card: plain defaults the student adjusts by hand
    TYPES.forEach((t) => t.templates.push(T(t.id + "-custom", "Custom (start from defaults)", t.id === "research" ? "Times 12, double-spaced, justified. Change anything below." : "Times 12, double-spaced. Change anything below.", { align: t.id === "research" ? "justify" : "left", headings: "left", indent: 0.5, citation: "none" })));

    const find = (typeId, tplId) => {
        const t = TYPES.find((x) => x.id === typeId);
        return t ? t.templates.find((x) => x.id === tplId) || null : null;
    };
    const collegeName = (code) => (COLLEGES.find((c) => c[0] === code) || [])[1] || "";

    // short human summary shown on template cards: "Long bond · Times New Roman 12 pt · Double · APA 7"
    const PAPER_LABEL = { short: "Short bond (8.5×11)", a4: "A4", long: "Long bond (8.5×13)" };
    const SPACING_LABEL = (s) => (s === 1 ? "Single" : s === 2 ? "Double" : s + " spacing");
    const CITE_LABEL = { none: "", apa: "APA", mla: "MLA", chicago: "Chicago", ieee: "IEEE" };
    function summary(o) {
        const bits = [PAPER_LABEL[o.paper], `${o.font} ${o.size} pt`, SPACING_LABEL(o.spacing), o.align === "justify" ? "Justified" : "Left-aligned"];
        if (CITE_LABEL[o.citation]) bits.push(CITE_LABEL[o.citation]);
        if (o.header !== "none") bits.push("CvSU header");
        return bits;
    }

    // shown above the formatting options on the website (and repeated in the README / documentation)
    const DISCLAIMER = "THESE ARE NOT OFFICIAL NOR THE ACTUAL FORMATTING FOR CVSU PAPERS. Every template is an assumed starting point based on common academic styles. Always follow your adviser's or college's official manual.";

    return { TYPES, COLLEGES, find, collegeName, summary, PAPER_LABEL, DISCLAIMER };
});
