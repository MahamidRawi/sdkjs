// Demo: generate a doc with the attachments TOC BAKED IN via the reusable component.
import { Document, Packer, Paragraph, TextRun, HeadingLevel, AlignmentType, PageBreak } from "docx";
import fs from "fs";
import { attachmentsTOC } from "./components/attachmentsToc.mjs";

const HE = "David Libre";
const he = (t, o = {}) => new TextRun({ text: t, rightToLeft: true, font: HE, size: 24, ...o });
const h1 = (t) => new Paragraph({ heading: HeadingLevel.HEADING_1, outlineLevel: 0, bidirectional: true, alignment: AlignmentType.RIGHT, spacing: { before: 160, after: 90 }, children: [he(t, { bold: true, size: 30, color: "1F3864" })] });
const body = (t) => new Paragraph({ bidirectional: true, alignment: AlignmentType.RIGHT, spacing: { after: 100 }, children: [he(t)] });
const pb = () => new Paragraph({ children: [new PageBreak()] });
const filler = "טקסט לדוגמה הממלא את הנספח כך שכל נספח מתפרס על עמוד נפרד.";

const sections = [
	"נספח 1: כתב מינוי מומחה מטעם בית המשפט",
	"נספח 2: חוות דעת רפואית מטעם התובע",
	"נספח 3: תיעוד רפואי מלא",
	"נספח 4: כתב ויתור על סודיות רפואית",
	"נספח 5: תלושי שכר ואישורי מעסיק",
	"נספח 6: תכתובת עם חברת הביטוח",
];

// Deterministic layout: page 1 holds the title + TOC; each section has a page break before it,
// so section i lands on page i + 2. That's how we know the page numbers at build time.
const items = sections.map((title, i) => ({ title, page: i + 2 }));

const children = [
	new Paragraph({ alignment: AlignmentType.CENTER, bidirectional: true, spacing: { after: 120 }, children: [he("מסמך נספחים — TOC מוטבע (רכיב קוד)", { bold: true, size: 40 })] }),
	new Paragraph({ alignment: AlignmentType.CENTER, bidirectional: true, spacing: { after: 240 }, children: [he("תיק אזרחי 12345-06-26", { size: 24, color: "666666" })] }),
	attachmentsTOC(items),            // <-- the reusable component does all the styling
];

sections.forEach((h) => { children.push(pb()); children.push(h1(h)); children.push(body(filler)); children.push(body(filler)); });

const doc = new Document({
	styles: { default: { document: { run: { font: HE } } } },
	sections: [{ properties: { page: { margin: { top: 1134, bottom: 1134, left: 1134, right: 1134 } } }, children }],
});

const out = "/Users/rawioli/Documents/poc/backend/files/toc-baked.docx";
Packer.toBuffer(doc).then((b) => { fs.writeFileSync(out, b); console.log("wrote", out, b.length, "bytes"); });
