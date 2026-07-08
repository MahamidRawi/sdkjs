# Attachments TOC (תוכן נספחים)

Generates a styled Hebrew RTL **attachments table of contents** — a two-column table
(narrow page column + wide name column) with a header rule, light-gray zebra striping,
blue underlined titles, and real page numbers.

Two independent ways to produce it:

## 1. Editor plugin (`config.json`, `code.js`, `index.html`)

An ONLYOFFICE plugin. Appears under the **תוספות / Plugins** tab as **תוכן נספחים**.
On click it:

- scans the document for real headings **by outline level** (`GetParaPr().GetOutlineLvl()`
  — the same signal a Word TOC's `\o` switch uses, so it works for any heading regardless
  of language/wording — not by text matching),
- reads each heading's page number as a **value** (`GetRange().GetStartPage()`, which forces
  a recalc, so numbers are correct immediately — no fields to refresh),
- inserts the styled table at the cursor,
- **replaces** an existing TOC in place if one is already present (re-click = one-click refresh).

No fields, no bookmarks — it's static text, so it never errors on edit/refresh. To update
after changing the document, click the button again.

**Install (dev):** copy this folder into the running Document Server at
`/var/www/onlyoffice/documentserver/sdkjs-plugins/{C01A70C5-1234-5678-9ABC-DEF012345678}/`
(the GUID in `config.json`), or bundle it via the build.

## 2. Code component (`codegen/attachmentsToc.mjs`)

A reusable [`docx`](https://www.npmjs.com/package/docx) component for **baking the same TOC
into generated documents** at build time:

```js
import { attachmentsTOC } from "./codegen/attachmentsToc.mjs";

// inside a section's children:
attachmentsTOC([
  { title: "נספח 1: כתב מינוי מומחה", page: 2 },
  { title: "נספח 2: חוות דעת רפואית", page: 3 },
  // ...or ranges: { title, startPage, endPage } with { range: true }
]);
```

Page numbers are values you pass (docx has no layout at build time): compute them from a
deterministic layout, a two-pass render, or `{ usePageRef: true }` for live PAGEREF fields.

See `codegen/examples/` for full generators.

## RTL note (important)

In an RTL (`bidi`) paragraph, ONLYOFFICE aligns **logically**: use `AlignmentType.START`
(= physical right) and `END` (= physical left), **not** `RIGHT`/`LEFT` — otherwise Hebrew
text flips to the wrong side. The component uses START/END accordingly.
