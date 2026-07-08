// Reusable "attachments TOC" component for docx generation.
//
//   import { attachmentsTOC } from "./components/attachmentsToc.mjs";
//   const toc = attachmentsTOC([
//     { title: "נספח 1: כתב מינוי מומחה", page: 2 },
//     { title: "נספח 2: חוות דעת רפואית", startPage: 3, endPage: 5 },
//   ], { range: true });
//   // ...then drop `toc` into your section's children array.
//
// Returns a docx `Table` styled like nispachim.docx: RTL, narrow page column + wide name
// column, header rule, light-gray zebra, blue underlined titles, bold page numbers, David Libre.
//
// Page numbers are VALUES you pass in (docx has no layout at build time). Three ways to get them:
//   1. Deterministic layout (a page break before each section) -> page = knownOffset + index.
//   2. Two-pass: render once, read pages (PyMuPDF / the editor's GetStartPage), regenerate.
//   3. Pass { usePageRef:true } to emit live PAGEREF fields (needs bookmarks at headings; the
//      reader must "update fields" — same tradeoff as any Word TOC field).

import {
	Table, TableRow, TableCell, Paragraph, TextRun,
	WidthType, AlignmentType, BorderStyle, VerticalAlign, HeightRule,
} from "docx";

const HE = "David Libre";
const BLUE = "1155CC";
const DARK = "222222";
const GRAY = "F4F4F4";
const RULE = "333333"; // header underline
const ROW = "E0E0E0";  // row separators

// column widths in DXA/twips (~18mm page, ~142mm name)
const W_PAGE = 1020;
const W_NAME = 8050;

const noneBorder = { style: BorderStyle.NONE, size: 0, color: "FFFFFF" };
const cellBorders = (bottomColor) => ({
	top: noneBorder, left: noneBorder, right: noneBorder,
	bottom: bottomColor ? { style: BorderStyle.SINGLE, size: 4, color: bottomColor } : noneBorder,
});

function cell({ width, shade, bottom, align, children }) {
	return new TableCell({
		width: { size: width, type: WidthType.DXA },
		shading: shade ? { fill: shade, type: "clear", color: "auto" } : undefined,
		borders: cellBorders(bottom),
		verticalAlign: VerticalAlign.CENTER,
		margins: { top: 60, bottom: 60, left: 120, right: 120 },
		children: [new Paragraph({ alignment: align, bidirectional: true, spacing: { after: 0 }, children })],
	});
}

export function attachmentsTOC(items, opts = {}) {
	const {
		nameHeader = "שם הנספח",
		pageHeader = "עמוד",
		font = HE,
		size = 24,       // 12pt (half-points)
		zebra = true,
		range = false,   // show "(עמודים X עד Y)" after the title
	} = opts;

	const he = (text, o = {}) => new TextRun({ text, rightToLeft: true, font, size, ...o });

	// header — cells in VISUAL LTR order for RTL: [ page (left) , name (right) ]
	// In an RTL (bidi) paragraph ONLYOFFICE aligns LOGICALLY: START = physical right, END = physical
	// left. Using RIGHT/LEFT here flips the text to the wrong side. So: name -> START, page -> END.
	const header = new TableRow({
		tableHeader: true,
		children: [
			cell({ width: W_PAGE, bottom: RULE, align: AlignmentType.END, children: [he(pageHeader, { bold: true })] }),
			cell({ width: W_NAME, bottom: RULE, align: AlignmentType.START, children: [he(nameHeader, { bold: true })] }),
		],
	});

	const rows = [header];
	items.forEach((it, i) => {
		const shade = zebra && i % 2 === 1 ? GRAY : undefined;
		const startPage = it.page ?? it.startPage;

		const nameRuns = [he(it.title, { color: BLUE, underline: {} })];
		if (range && it.startPage != null && it.endPage != null) {
			nameRuns.push(he(`  (עמודים ${it.startPage} עד ${it.endPage})`, { color: DARK }));
		}

		rows.push(new TableRow({
			children: [
				cell({ width: W_PAGE, shade, bottom: ROW, align: AlignmentType.END, children: [he(String(startPage ?? "—"), { bold: true })] }),
				cell({ width: W_NAME, shade, bottom: ROW, align: AlignmentType.START, children: nameRuns }),
			],
		}));
	});

	return new Table({
		// NOTE: cells are authored in visual LTR order [page-left, name-right]. ONLYOFFICE ignores
		// bidiVisual and renders tables LTR, so this order gives the correct RTL look (name on the
		// right, page on the left) — same trick nispachim.docx used. Do NOT add visuallyRightToLeft.
		// Fixed DXA width (sum of columns), like nispachim.docx. A pct-width table with dxa
		// cells makes ONLYOFFICE's editor re-flow columns/alignment (breaks the RTL look).
		width: { size: W_PAGE + W_NAME, type: WidthType.DXA },
		columnWidths: [W_PAGE, W_NAME],
		borders: {
			top: noneBorder, bottom: noneBorder, left: noneBorder, right: noneBorder,
			insideHorizontal: noneBorder, insideVertical: noneBorder,
		},
		rows,
	});
}
