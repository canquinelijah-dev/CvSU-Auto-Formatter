# CvSU Auto Formatter - Progress 9

Everything from progress 7 (templates, CvSU header, cover page, live preview of your own file, responsive layout)
plus a full redesign in the style of the Labubu reference site: lively dark-glass interface, animated background,
pop-up hover effects, and a proper site navigation.

## Run it

```
npm install        # or copy node_modules from progress6 (same dependencies)
npm start          # then open http://localhost:3000
npm test           # 5 automated tests (each groups several checks)
```

Open the site through the server, not by double-clicking `index.html`.
PDF needs Node 22.13+. Old `.doc` / `.rtf` need LibreOffice: `ENABLE_LIBREOFFICE=1 npm start`.

## IMPORTANT: the formatting is assumed, not official
**THESE ARE NOT OFFICIAL NOR THE ACTUAL FORMATTING FOR CVSU PAPERS.** We have not yet collected the real CvSU manual
formatting. Every template is an assumed starting point based on common styles (APA, MLA, Chicago, IEEE) and typical
manuscript layouts. A red-flag box saying this is shown above the formatting options and above the template list.
Real CvSU formats can be added later by editing `public/templates.js` (see "Editing templates").

## What changed since progress 8 (Progress 9)
- **Research Paper is now JUSTIFIED.** Every Research Paper template (CvSU Departmental, APA, MLA, Chicago, IEEE and Custom)
  uses justified body text. Headings and real title lines stay centered; reference entries stay left with a hanging indent.
  A centered line that ends like a sentence (a body paragraph that was centered by mistake) now follows the template
  alignment instead of staying centered.
- **CvSU logo is optional.** New checkbox "Include the CvSU logo (header picture)" in Step 5. It is ON by default, so the logo
  appears on the preview and in the downloaded file automatically. Untick it and both the preview and the file lose it.
  The "CvSU logo placement" list (first page only / every page) is available while the logo is on.
  Every template now starts with the logo on (before, many templates had it off).
- **Disclaimer box** above the template list and above the formatting options.
- **Tests cut to 5** (was 45 small checks). See "Tests" below.
- Reorder: "CvSU Departmental" is the first Research Paper template.

## Tests (npm test, 5 tests)
1. Security gate (headers, path traversal, origin, upload limits, rate limit)
2. File lifecycle (format, download, delete, auto-erase)
3. Research Paper alignment is justified (the reported bug; fails if the old behavior returns)
4. CvSU logo toggle (default ON, OFF removes the picture from the file)
5. Other file types (.txt .md .odt .pdf) and template/option safety

## Known limits (be honest in the defense)
- Formats are assumed, not the official CvSU manual. The "masipad-3 defense" format from a classmate was NOT yet built in
  (the file was not in the Progress 9 upload); it is a planned update.
- Heading detection is a guess (Word heading styles, or short lines like "Chapter 1" / ALL CAPS). Always check the result.
- PDF / TXT / MD / ODT are converted as text only: images, tables and complex layouts are not kept.
- The preview is close but not identical to Word (browser fonts, first 8 pages only).
- Files live in server memory for 2 hours; a server restart erases them earlier. Free hosting is slow (0.1 CPU, 512 MB).
- Max upload 10 MB, 20 formatted files per visitor per hour, PDFs up to 150 pages.
- The logo is the CvSU header picture in `public/assets/cvsu-header.png`; its official use is not confirmed.
- Not covered: table of contents, automatic numbering of tables/figures, grammar or content checking.

## What changed since progress 7

**Look and feel (from the Labubu reference)**
- Deep CvSU green-to-gold drifting gradient background, floating light orbs, and a spotlight that follows the mouse.
- Gold torch-dot cursor on desktop (normal cursor on touch screens and in form fields).
- Black sticky header with a gold underline, the seal that spins on hover, nav links with a sliding gold underline.
- Cards, template cards, buttons, chips, the upload box, zoom buttons and even preview pages **pop up** on hover
  (lift, slight tilt, badge spin). Selected cards get a gold glow and a check mark.
- Smooth rise-in on page load and reveal-on-scroll for the info sections.
- Everything respects "reduce motion": animations switch off for people who ask for it.

**Navigation**
- New one-page site: **Home** (hero) - **How it works** - **Format a paper** - **Privacy** - CvSU site.
- The nav highlights the section you are in as you scroll. On phones the nav becomes a swipeable row.
- The formatter is now a guided 5-step flow (type, template, upload, details, review). Each finished step gets a green check.

**Logo**
- The seal now shows as the logo itself: transparent, no white circle, no padding box. It is used in the header,
  hero and browser tab (favicon), and it displays correctly everywhere because the server now serves image files.
- The CvSU header image is used for the Word templates and the preview pages.

**Final polish**
- Segmented Before / After / Both control fixed (hidden radio dots), single-row sticky action bar on phones.
- Hero spacing fixed on small screens.
- JavaScript split into small files (`textparse`, `formatter`, `templates`, `preview`, `retention`, `app`, `effects`) instead of one large bundle.
- Decorative effects live only in `effects.js`; if it fails to load, the site still works.

## Fonts and the security policy
The page loads two Google Fonts (Fraunces and Nunito Sans). The server's Content-Security-Policy allows exactly
`fonts.googleapis.com` and `fonts.gstatic.com` for that. If you want a 100% self-hosted site, download the fonts into
`public/assets/`, change the two `<link>` tags in `public/index.html`, and start the server with `GOOGLE_FONTS=0`.
Without internet the site falls back to Georgia / Verdana and still looks fine.

## Editing templates
`public/templates.js` holds every template (font, size, spacing, margins, indent, alignment, headings, page numbers,
citation style, CvSU header). Change a number, refresh the page. Wrong values are corrected automatically by the server.
