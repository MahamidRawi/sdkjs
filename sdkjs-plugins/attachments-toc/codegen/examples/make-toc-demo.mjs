import { Document, Packer, Paragraph, TextRun, HeadingLevel, AlignmentType, PageBreak } from "docx";
import fs from "fs";

const HE = "David Libre";
const he = (text, o = {}) => new TextRun({ text, rightToLeft: true, font: HE, size: 24, ...o });

// h1 / h2 carry an EXPLICIT outlineLevel so ApiParaPr.GetOutlineLvl() returns it (1 / 2),
// which is exactly what the plugin now keys off (no text sniffing).
const h1 = (text) => new Paragraph({
	heading: HeadingLevel.HEADING_1, outlineLevel: 0,
	bidirectional: true, alignment: AlignmentType.RIGHT,
	spacing: { before: 160, after: 90 },
	children: [he(text, { bold: true, size: 30, color: "1F3864" })]
});
const h2 = (text) => new Paragraph({
	heading: HeadingLevel.HEADING_2, outlineLevel: 1,
	bidirectional: true, alignment: AlignmentType.RIGHT,
	spacing: { before: 120, after: 70 },
	children: [he(text, { bold: true, size: 26, color: "2E5496" })]
});
const body = (text) => new Paragraph({
	bidirectional: true, alignment: AlignmentType.RIGHT, spacing: { after: 100 },
	children: [he(text)]
});
const pb = () => new Paragraph({ children: [new PageBreak()] });

const filler = "זהו טקסט לדוגמה הממלא את תוכן הנספח כדי שכל נספח יתפרס על עמוד נפרד. הוא מדגים כיצד הפלאגין קורא את מספר העמוד בפועל מתוך פריסת המסמך.";

const children = [];

// title page
children.push(new Paragraph({ alignment: AlignmentType.CENTER, bidirectional: true, spacing: { after: 160 }, children: [he("מסמך נספחים לדוגמה", { bold: true, size: 44 })] }));
children.push(new Paragraph({ alignment: AlignmentType.CENTER, bidirectional: true, spacing: { after: 400 }, children: [he("תיק אזרחי 12345-06-26", { size: 26, color: "666666" })] }));
children.push(new Paragraph({ alignment: AlignmentType.CENTER, bidirectional: true, spacing: { after: 80 }, children: [he("↓ מקם כאן את הסמן ↓", { size: 24, color: "888888" })] }));
children.push(new Paragraph({ alignment: AlignmentType.CENTER, bidirectional: true, children: [he("תוספות ← תוכן נספחים", { size: 24, bold: true, color: "1155CC" })] }));

// sections — each on its own page; #3 has two H2 sub-sections to prove multi-level detection
const sections = [
	{ h: "נספח 1: כתב מינוי מומחה מטעם בית המשפט", subs: [] },
	{ h: "נספח 2: חוות דעת רפואית מטעם התובע", subs: [] },
	{ h: "נספח 3: תיעוד רפואי מלא", subs: ["3.1 סיכומי ביקור במרפאה", "3.2 בדיקות הדמיה ופענוחים"] },
	{ h: "נספח 4: כתב ויתור על סודיות רפואית", subs: [] },
	{ h: "נספח 5: תלושי שכר ואישורי מעסיק", subs: [] },
	{ h: "נספח 6: תכתובת עם חברת הביטוח", subs: [] },
];

sections.forEach((s) => {
	children.push(pb());
	children.push(h1(s.h));
	children.push(body(filler));
	s.subs.forEach((sub) => { children.push(h2(sub)); children.push(body(filler)); });
});

const doc = new Document({
	styles: { default: { document: { run: { font: HE } } } },
	sections: [{
		properties: { page: { margin: { top: 1134, bottom: 1134, left: 1134, right: 1134 } } },
		children,
	}],
});

const out = "/Users/rawioli/Documents/poc/backend/files/toc-demo.docx";
Packer.toBuffer(doc).then((buf) => { fs.writeFileSync(out, buf); console.log("wrote", out, buf.length, "bytes"); });
