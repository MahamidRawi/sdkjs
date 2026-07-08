(function (window, undefined) {
	// Click in the Plugins tab -> insert a styled TOC table of the document's נספח/פרק headings.
	// Robust by design: page numbers are read as plain VALUES (ApiRange.GetStartPage, which forces
	// a recalc) and inserted as static text -- NO fields, NO bookmarks, NO UpdateAllFields. So it
	// never errors on edit/refresh. To refresh after changing the doc, just click the button again.
	window.Asc.plugin.init = function () {
		this.callCommand(function () {
			var HE = "David Libre";
			var SZ = 24; // 12pt (half-points), same as the reference doc
			var BLUE = [17, 85, 204];
			var oDoc = Api.GetDocument();
			var count = oDoc.GetElementsCount();

			// 1) scan headings by OUTLINE LEVEL — the real TOC signal (Heading 1..9 == the \o
			//    switch in a Word TOC). Effective level comes from the heading STYLE, so this
			//    catches any heading regardless of language/text; body text returns undefined.
			var items = [];
			for (var i = 0; i < count; i++) {
				var el = oDoc.GetElement(i);
				if (!el.GetClassType || el.GetClassType() !== "paragraph") continue;
				var lvl;
				try { lvl = el.GetParaPr().GetOutlineLvl(); } catch (e) {}
				if (typeof lvl !== "number") continue; // not a heading -> skip
				var t = "";
				try { t = (el.GetText() || "").trim(); } catch (e) {}
				if (!t) continue;
				var page = "—";
				try { page = String(el.GetRange().GetStartPage() + 1); } catch (e) {}
				items.push({ text: t, page: page, level: lvl });
			}
			if (items.length === 0) {
				var note = Api.CreateParagraph(); note.SetJc("right");
				var nr = note.AddText("לא נמצאו כותרות נספח/פרק במסמך."); nr.SetFontFamily(HE); nr.SetFontSize(SZ);
				oDoc.InsertContent([note]); return;
			}

			// 2) styled table
			var oTable = Api.CreateTable(items.length + 1, 2);
			var W_PAGE = 1020, W_NAME = 8050; // ~18mm / ~142mm (twips)

			function prep(oCell, twips, gray, rule) {
				try {
					var pr = Api.CreateTableCellPr();
					pr.SetWidth("twips", twips);
					if (rule) { try { pr.SetCellBorderBottom("single", 8, 0, 51, 51, 51); } catch (e) {} }
					oCell.SetCellPr(pr);
				} catch (e) {}
				if (gray) { try { oCell.SetBackgroundColor(244, 244, 244); } catch (e) {} }
				try { var tp = Api.CreateTextPr(); tp.SetFontFamily(HE); tp.SetFontSize(SZ); oCell.SetTextPr(tp); } catch (e) {}
				return oCell.GetContent().GetElement(0);
			}
			function run(p, text, rgb, bold, underline) {
				var r = p.AddText(text);
				r.SetFontFamily(HE); r.SetFontSize(SZ);
				if (rgb) r.SetColor(rgb[0], rgb[1], rgb[2]);
				if (bold) r.SetBold(true);
				if (underline) r.SetUnderline(true);
				return r;
			}

			// header (bottom rule): [ עמוד (left) , שם הנספח (right) ]
			var H = oTable.GetRow(0);
			var hp = prep(H.GetCell(0), W_PAGE, false, true); hp.SetJc("left"); run(hp, "עמוד", null, true, false);
			var hn = prep(H.GetCell(1), W_NAME, false, true); hn.SetJc("right"); run(hn, "שם הנספח", null, true, false);

			for (var j = 0; j < items.length; j++) {
				var it = items[j];
				var gray = (j % 2 === 1);
				var rw = oTable.GetRow(j + 1);
				var pc = prep(rw.GetCell(0), W_PAGE, gray, false); pc.SetJc("left"); run(pc, it.page, null, true, false);
				var nc = prep(rw.GetCell(1), W_NAME, gray, false); nc.SetJc("right"); run(nc, it.text, BLUE, false, true);
			}

			// If a TOC we made already exists (header contains "שם הנספח"), select it so the
			// insert REPLACES it in place. Result: re-clicking = one-click full refresh
			// (titles + pages), no manual delete, no leftover duplicate.
			try {
				for (var q = 0; q < count; q++) {
					var qe = oDoc.GetElement(q);
					if (!qe.GetClassType || qe.GetClassType() !== "table") continue;
					var htxt = "";
					try {
						var r0 = qe.GetRow(0);
						htxt = (r0.GetCell(0).GetContent().GetElement(0).GetText() || "") + " " +
							(r0.GetCell(1).GetContent().GetElement(0).GetText() || "");
					} catch (e) {}
					if (htxt.indexOf("שם הנספח") !== -1) { qe.GetRange().Select(); break; }
				}
			} catch (e) {}

			oDoc.InsertContent([oTable]); // replaces the selected old TOC, or inserts at the cursor
		}, true); // insert + close. Static text only -- nothing to update or break.
	};

	window.Asc.plugin.button = function () { this.executeCommand("close", ""); };
})(window, undefined);
