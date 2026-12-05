# CvSU Auto Formatter - Progress 8 (final)

Everything from progress 7 (templates, CvSU header, cover page, live preview of your own file, responsive layout)
plus a full redesign in the style of the Labubu reference site: lively dark-glass interface, animated background,
pop-up hover effects, and a proper site navigation.

## Run it

```
npm install        # or copy node_modules from progress6 (same dependencies)
npm start          # then open http://localhost:3000
npm test           # 44 automated checks
```

Open the site through the server, not by double-clicking `index.html`.
PDF needs Node 22.13+. Old `.doc` / `.rtf` need LibreOffice: `ENABLE_LIBREOFFICE=1 npm start`.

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
