import { describe, it, expect } from "vitest";
import {
	read,
	write,
	createWorkbook,
	appendSheet,
	arrayToSheet,
	sheetToArray,
	sheetToJson,
	createSheet,
	setCellStyle,
	styleRange,
	mergeCells,
	setRowHeight,
	setColumnWidth,
	freezePanes,
	setArrayFormula,
	setCellHyperlink,
	setCellInternalLink,
	addCellComment,
	setSheetVisibility,
	encodeCell,
	type WorkBook,
	type ReadOptions,
	type WriteOptions,
	type CellStyle,
} from "./index.js";
import { zipRead, zipReadString } from "./zip/index.js";

/** Write a workbook to XLSX bytes then read it back. */
async function roundtrip(wb: WorkBook, writeOpts?: WriteOptions, readOpts?: ReadOptions): Promise<WorkBook> {
	const u8 = await write(wb, writeOpts);
	return read(u8, readOpts);
}

// ---------------------------------------------------------------------------
// 1. Cell Types
// ---------------------------------------------------------------------------
describe("Cell Types", () => {
	it("boolean true survives roundtrip", async () => {
		const ws = arrayToSheet([[true]]);
		const wb2 = await roundtrip(createWorkbook(ws, "S"));
		const cell = wb2.Sheets.S.A1;
		expect(cell.t).toBe("b");
		expect(cell.v).toBe(true);
	});

	it("boolean false survives roundtrip", async () => {
		const ws = arrayToSheet([[false]]);
		const wb2 = await roundtrip(createWorkbook(ws, "S"));
		const cell = wb2.Sheets.S.A1;
		expect(cell.t).toBe("b");
		expect(cell.v).toBe(false);
	});

	it("number survives roundtrip", async () => {
		const ws = arrayToSheet([[42.5]]);
		const wb2 = await roundtrip(createWorkbook(ws, "S"));
		const cell = wb2.Sheets.S.A1;
		expect(cell.t).toBe("n");
		expect(cell.v).toBe(42.5);
	});

	it("error cell (#N/A) survives roundtrip", async () => {
		const ws = createSheet();
		ws.A1 = { t: "e", v: 0x2a }; // #N/A
		ws["!ref"] = "A1";
		const wb2 = await roundtrip(createWorkbook(ws, "S"));
		const cell = wb2.Sheets.S.A1;
		expect(cell.t).toBe("e");
		expect(cell.v).toBe(0x2a);
	});

	it("string survives roundtrip", async () => {
		const ws = arrayToSheet([["hello world"]]);
		const wb2 = await roundtrip(createWorkbook(ws, "S"));
		const cell = wb2.Sheets.S.A1;
		expect(cell.t).toBe("s");
		expect(cell.v).toBe("hello world");
	});

	it("date stored as serial number survives roundtrip", async () => {
		const ws = createSheet();
		ws.A1 = { t: "n", v: 44927 }; // 2023-01-01 as serial
		ws["!ref"] = "A1";
		const wb2 = await roundtrip(createWorkbook(ws, "S"));
		expect(wb2.Sheets.S.A1.v).toBe(44927);
	});

	it("date serials with date styles read as correct UTC dates with cellDates", async () => {
		const ws = createSheet();
		ws.A1 = { t: "n", v: 45292, z: "m/d/yy" };
		ws["!ref"] = "A1";

		const bytes = await write(createWorkbook(ws, "S"), { cellStyles: true });
		const wb2 = await read(bytes, { cellDates: true, UTC: true });

		expect(wb2.Sheets.S.A1.t).toBe("d");
		expect((wb2.Sheets.S.A1.v as Date).toISOString()).toBe("2024-01-01T00:00:00.000Z");
	});
});

// ---------------------------------------------------------------------------
// 2. Number Values
// ---------------------------------------------------------------------------
describe("Number Values", () => {
	it("floating point precision preserved", async () => {
		const ws = arrayToSheet([[3.14159265358979]]);
		const wb2 = await roundtrip(createWorkbook(ws, "S"));
		expect(wb2.Sheets.S.A1.v).toBeCloseTo(3.14159265358979, 10);
	});

	it("negative number survives roundtrip", async () => {
		const ws = arrayToSheet([[-999.99]]);
		const wb2 = await roundtrip(createWorkbook(ws, "S"));
		expect(wb2.Sheets.S.A1.v).toBe(-999.99);
	});

	it("zero survives roundtrip", async () => {
		const ws = arrayToSheet([[0]]);
		const wb2 = await roundtrip(createWorkbook(ws, "S"));
		expect(wb2.Sheets.S.A1.v).toBe(0);
	});
});

// ---------------------------------------------------------------------------
// 3. Date Systems
// ---------------------------------------------------------------------------
describe("Date Systems", () => {
	it("default 1900 date system roundtrip", async () => {
		const ws = arrayToSheet([[44927]]); // 2023-01-01
		const wb = createWorkbook(ws, "S");
		const wb2 = await roundtrip(wb);
		expect(wb2.Sheets.S.A1.v).toBe(44927);
	});

	it("date1904 flag persists on roundtrip", async () => {
		const ws = arrayToSheet([[1]]);
		const wb = createWorkbook(ws, "S");
		wb.Workbook = { WBProps: { date1904: true } };
		const wb2 = await roundtrip(wb);
		expect(wb2.Workbook?.WBProps?.date1904).toBe(true);
	});

	it("date1904=false is default", async () => {
		const ws = arrayToSheet([[1]]);
		const wb2 = await roundtrip(createWorkbook(ws, "S"));
		// date1904 should be falsy (either false or undefined)
		expect(wb2.Workbook?.WBProps?.date1904).toBeFalsy();
	});
});

// ---------------------------------------------------------------------------
// 4. String Handling
// ---------------------------------------------------------------------------
describe("String Handling", () => {
	it("multiple distinct strings roundtrip", async () => {
		const ws = arrayToSheet([["alpha"], ["beta"], ["gamma"]]);
		const wb2 = await roundtrip(createWorkbook(ws, "S"));
		const rows = sheetToJson<{ A: string }>(wb2.Sheets.S, { header: "A" });
		expect(rows.map((r) => r.A)).toStrictEqual(["alpha", "beta", "gamma"]);
	});

	it("duplicate strings in multiple cells", async () => {
		const ws = arrayToSheet([["dup"], ["dup"], ["dup"]]);
		const wb2 = await roundtrip(createWorkbook(ws, "S"));
		const rows = sheetToJson<{ A: string }>(wb2.Sheets.S, { header: "A" });
		expect(rows.every((r) => r.A === "dup")).toBe(true);
	});
});

// ---------------------------------------------------------------------------
// 5. Formulas
// ---------------------------------------------------------------------------
describe("Formulas", () => {
	it("regular formula roundtrips", async () => {
		const ws = createSheet();
		ws.A1 = { t: "n", v: 3, f: "1+2" };
		ws["!ref"] = "A1";
		const wb2 = await roundtrip(createWorkbook(ws, "S"));
		expect(wb2.Sheets.S.A1.f).toBe("1+2");
		expect(wb2.Sheets.S.A1.v).toBe(3);
	});

	it("array formula via setArrayFormula roundtrips", async () => {
		const ws = arrayToSheet([
			[1, 10],
			[2, 20],
		]);
		setArrayFormula(ws, "C1:C2", "A1:A2*B1:B2");
		const wb2 = await roundtrip(createWorkbook(ws, "S"));
		const c1 = wb2.Sheets.S.C1;
		expect(c1.f).toBe("A1:A2*B1:B2");
		expect(c1.F).toBe("C1:C2");
	});

	it("dynamic array formula flag set via API", async () => {
		const ws = createSheet();
		ws.A1 = { t: "n", v: 0 };
		ws["!ref"] = "A1:A2";
		setArrayFormula(ws, "A1:A2", "SORT(B1:B10)", true);
		// Verify the API sets D flag on the source cell
		expect(ws.A1.D).toBe(true);
		expect(ws.A1.f).toBe("SORT(B1:B10)");
		const wb2 = await roundtrip(createWorkbook(ws, "S"));
		expect(wb2.Sheets.S.A1.f).toBe("SORT(B1:B10)");
		expect(wb2.Sheets.S.A1.D).toBe(true);
	});

	it("formula without pre-computed value", async () => {
		const ws = createSheet();
		ws.A1 = { t: "n", f: "TODAY()" }; // no .v
		ws["!ref"] = "A1";
		setCellStyle(ws.A1, { numFmt: "yyyy-mm-dd" });
		const wb2 = await roundtrip(createWorkbook(ws, "S"), { cellStyles: true }, { cellStyles: true });
		const result = wb2.Sheets.S;
		expect(result.A1).toMatchObject({ t: "n", f: "TODAY()" });
		expect(result.A1.v).toBeUndefined();
		expect(result.A1.s?.numFmt).toBe("yyyy-mm-dd");
		expect(sheetToArray(result)).toStrictEqual([[]]);
		expect(sheetToArray(result, { raw: false })).toStrictEqual([[]]);
		expect(sheetToArray(result, { dateOutput: "iso" })).toStrictEqual([[]]);
		expect(sheetToArray(result, { defval: "BLANK" })).toStrictEqual([["BLANK"]]);
		expect(sheetToJson(result, { header: ["value"], blankrows: true })).toStrictEqual([{}]);
		expect(sheetToJson(result, { header: ["value"], raw: false, blankrows: true })).toStrictEqual([{}]);
		expect(sheetToJson(result, { header: ["value"], dateOutput: "iso", blankrows: true })).toStrictEqual([{}]);
		expect(sheetToJson(result, { header: ["value"], defval: "BLANK" })).toStrictEqual([{ value: "BLANK" }]);
	});
});

// ---------------------------------------------------------------------------
// 6. Merged Cells
// ---------------------------------------------------------------------------
describe("Merged Cells", () => {
	it("single merge range roundtrips", async () => {
		const ws = arrayToSheet([["merged"]]);
		ws["!merges"] = [{ s: { r: 0, c: 0 }, e: { r: 1, c: 1 } }];
		const wb2 = await roundtrip(createWorkbook(ws, "S"));
		expect(wb2.Sheets.S["!merges"]).toHaveLength(1);
		expect(wb2.Sheets.S["!merges"]![0].s).toStrictEqual({ r: 0, c: 0 });
		expect(wb2.Sheets.S["!merges"]![0].e).toStrictEqual({ r: 1, c: 1 });
	});

	it("multiple merge ranges roundtrip", async () => {
		const ws = arrayToSheet([
			["a", "", "b"],
			["", "", ""],
		]);
		ws["!merges"] = [
			{ s: { r: 0, c: 0 }, e: { r: 1, c: 1 } },
			{ s: { r: 0, c: 2 }, e: { r: 1, c: 2 } },
		];
		const wb2 = await roundtrip(createWorkbook(ws, "S"));
		expect(wb2.Sheets.S["!merges"]).toHaveLength(2);
	});

	it("merge with cell data preserved", async () => {
		const ws = arrayToSheet([["top-left"]]);
		ws["!merges"] = [{ s: { r: 0, c: 0 }, e: { r: 2, c: 2 } }];
		const wb2 = await roundtrip(createWorkbook(ws, "S"));
		expect(wb2.Sheets.S.A1.v).toBe("top-left");
		expect(wb2.Sheets.S["!merges"]).toHaveLength(1);
	});
});

// ---------------------------------------------------------------------------
// 7. Hyperlinks
// ---------------------------------------------------------------------------
describe("Hyperlinks", () => {
	it("setCellHyperlink sets cell.l", () => {
		const cell = { t: "s" as const, v: "click" };
		setCellHyperlink(cell, "https://example.com", "Example");
		expect(cell.l!.Target).toBe("https://example.com");
		expect(cell.l!.Tooltip).toBe("Example");
	});

	it("setCellInternalLink sets # prefix", () => {
		const cell = { t: "s" as const, v: "go" };
		setCellInternalLink(cell, "Sheet2!A1");
		expect(cell.l!.Target).toBe("#Sheet2!A1");
	});

	it("round-trips internal and external links and leaves removed links out of the package", async () => {
		const ws = arrayToSheet([["Internal", "External", "Removed"]]);
		const sheetName = "Sales & Ops";
		const location = "'Sales & Ops'!B1";
		const external = "https://example.com/report?a=1&b=2";
		setCellInternalLink(ws.A1, location, 'Open "Sales"');
		setCellHyperlink(ws.B1, external + "#totals", "Reports & totals");
		setCellHyperlink(ws.C1, "https://example.com/removed");
		setCellHyperlink(ws.C1);
		ws.D2 = { t: "z" };
		setCellInternalLink(ws.D2, location);

		const bytes = await write(createWorkbook(ws, sheetName));
		const zip = await zipRead(bytes);
		const xml = zipReadString(zip, "xl/worksheets/sheet1.xml");
		const rels = zipReadString(zip, "xl/worksheets/_rels/sheet1.xml.rels");
		expect(xml).toContain('<hyperlink ref="A1" location="&apos;Sales &amp; Ops&apos;!B1"');
		expect(xml).toContain('<hyperlink ref="B1" location="totals" r:id="rId1"');
		expect(xml).not.toContain('<hyperlink ref="C1"');
		expect(rels).toContain('Target="https://example.com/report?a=1&amp;b=2" TargetMode="External"');
		expect(rels?.match(/<Relationship /g)).toHaveLength(1);

		const imported = await read(bytes, { dense: true });
		const restored = await roundtrip(imported);
		const sheet = restored.Sheets[sheetName];
		expect(sheet.A1.l).toStrictEqual({ Target: "#" + location, Tooltip: 'Open "Sales"' });
		expect(sheet.B1.l).toStrictEqual({ Target: external + "#totals", Tooltip: "Reports & totals" });
		expect(sheet.C1.l).toBeUndefined();
		expect(sheet.D2.l).toStrictEqual({ Target: "#" + location });
	});

	it("writes internal links without creating a sheet relationships part", async () => {
		const sheet = arrayToSheet([["Go"]]);
		setCellInternalLink(sheet.A1, "S!A1");
		const bytes = await write(createWorkbook(sheet, "S"));
		const zip = await zipRead(bytes);
		expect(zipReadString(zip, "xl/worksheets/_rels/sheet1.xml.rels")).toBeNull();
		const restored = await read(bytes);
		expect(restored.Sheets.S.A1.l?.Target).toBe("#S!A1");
	});
});

// ---------------------------------------------------------------------------
// 8. Comments — API only
// ---------------------------------------------------------------------------
describe("Comments — API only", () => {
	it("addCellComment sets cell.c", () => {
		const cell = { t: "s" as const, v: "data" };
		addCellComment(cell, "review this", "Alice");
		expect(cell.c).toHaveLength(1);
		expect(cell.c![0].t).toBe("review this");
		expect(cell.c![0].a).toBe("Alice");
	});

	it("default author is SheetJS", () => {
		const cell = { t: "s" as const, v: "data" };
		addCellComment(cell, "note");
		expect(cell.c![0].a).toBe("SheetJS");
	});

	it("multiple comments on one cell", () => {
		const cell = { t: "s" as const, v: "data" };
		addCellComment(cell, "first");
		addCellComment(cell, "second");
		expect(cell.c).toHaveLength(2);
		expect(cell.c![0].t).toBe("first");
		expect(cell.c![1].t).toBe("second");
	});
});

// ---------------------------------------------------------------------------
// 9. Column/Row Properties
// ---------------------------------------------------------------------------
describe("Column/Row Properties", () => {
	it("column width roundtrips with cellStyles", async () => {
		const ws = arrayToSheet([[1]]);
		ws["!cols"] = [{ width: 20 }];
		const wb2 = await roundtrip(createWorkbook(ws, "S"), undefined, { cellStyles: true });
		expect(wb2.Sheets.S["!cols"]).toBeDefined();
		expect(wb2.Sheets.S["!cols"]![0].width).toBeCloseTo(20, 0);
	});

	it("preserves explicit zero widths, hidden flags and the unspecified width fallback", async () => {
		const sheet = arrayToSheet([[1, 2, 3]]);
		sheet["!cols"] = [{}, { hidden: true }, { hidden: true }];
		setColumnWidth(sheet, 0, 0);
		setColumnWidth(sheet, 1, 0);
		const workbook = await roundtrip(createWorkbook(sheet, "S"), undefined, { cellStyles: true });
		expect(workbook.Sheets.S["!cols"]).toMatchObject([
			{ width: 0 },
			{ width: 0, hidden: true },
			{ width: 9.140625, hidden: true },
		]);
		const restored = await roundtrip(workbook, undefined, { cellStyles: true });
		expect(restored.Sheets.S["!cols"]).toStrictEqual(workbook.Sheets.S["!cols"]);
	});

	it("hidden column roundtrips with cellStyles", async () => {
		const ws = arrayToSheet([[1, 2]]);
		ws["!cols"] = [undefined as any, { hidden: true, width: 9.140625 }];
		const wb2 = await roundtrip(createWorkbook(ws, "S"), undefined, { cellStyles: true });
		expect(wb2.Sheets.S["!cols"]![1].hidden).toBe(true);
	});

	it("row height (hpt) roundtrips", async () => {
		const ws = arrayToSheet([[1]]);
		ws["!rows"] = [{ hpt: 30 }];
		const wb2 = await roundtrip(createWorkbook(ws, "S"));
		expect(wb2.Sheets.S["!rows"]).toBeDefined();
		expect(wb2.Sheets.S["!rows"]![0].hpt).toBe(30);
	});

	it("hidden row roundtrips", async () => {
		const ws = arrayToSheet([[1], [2]]);
		ws["!rows"] = [undefined as any, { hidden: true }];
		const wb2 = await roundtrip(createWorkbook(ws, "S"));
		expect(wb2.Sheets.S["!rows"]![1].hidden).toBe(true);
	});

	it("multiple columns mixed properties", async () => {
		const ws = arrayToSheet([[1, 2, 3]]);
		ws["!cols"] = [{ width: 15 }, { hidden: true, width: 9.140625 }, { width: 25 }];
		const wb2 = await roundtrip(createWorkbook(ws, "S"), undefined, { cellStyles: true });
		const cols = wb2.Sheets.S["!cols"]!;
		expect(cols[0].width).toBeCloseTo(15, 0);
		expect(cols[1].hidden).toBe(true);
		expect(cols[2].width).toBeCloseTo(25, 0);
	});
});

// ---------------------------------------------------------------------------
// 10. Sheet Visibility
// ---------------------------------------------------------------------------
describe("Sheet Visibility", () => {
	it("default sheet is visible (0)", async () => {
		const wb = createWorkbook(arrayToSheet([[1]]), "S1");
		appendSheet(wb, arrayToSheet([[2]]), "S2");
		setSheetVisibility(wb, "S1", 0);
		const wb2 = await roundtrip(wb);
		expect(wb2.Workbook?.Sheets?.[0]?.Hidden).toBeFalsy();
	});

	it("hidden sheet (1) roundtrips", async () => {
		const wb = createWorkbook(arrayToSheet([[1]]), "Visible");
		appendSheet(wb, arrayToSheet([[2]]), "Hidden");
		setSheetVisibility(wb, "Hidden", 1);
		const wb2 = await roundtrip(wb);
		expect(wb2.Workbook?.Sheets?.[1]?.Hidden).toBe(1);
	});

	it("very hidden sheet (2) roundtrips", async () => {
		const wb = createWorkbook(arrayToSheet([[1]]), "Visible");
		appendSheet(wb, arrayToSheet([[2]]), "VeryHidden");
		setSheetVisibility(wb, "VeryHidden", 2);
		const wb2 = await roundtrip(wb);
		expect(wb2.Workbook?.Sheets?.[1]?.Hidden).toBe(2);
	});
});

// ---------------------------------------------------------------------------
// 11. AutoFilter
// ---------------------------------------------------------------------------
describe("AutoFilter", () => {
	it("basic autofilter ref roundtrips", async () => {
		const ws = arrayToSheet([
			["Name", "Score"],
			["A", 1],
		]);
		ws["!autofilter"] = { ref: "A1:B2" };
		const wb2 = await roundtrip(createWorkbook(ws, "S"));
		expect(wb2.Sheets.S["!autofilter"]!.ref).toBe("A1:B2");
	});

	it("autofilter with data", async () => {
		const ws = arrayToSheet([
			["Col1", "Col2"],
			["x", 10],
			["y", 20],
			["z", 30],
		]);
		ws["!autofilter"] = { ref: "A1:B4" };
		const wb2 = await roundtrip(createWorkbook(ws, "S"));
		expect(wb2.Sheets.S["!autofilter"]!.ref).toBe("A1:B4");
		const rows = sheetToJson(wb2.Sheets.S);
		expect(rows).toHaveLength(3);
	});
});

// ---------------------------------------------------------------------------
// 12. Defined Names
// ---------------------------------------------------------------------------
describe("Defined Names", () => {
	it("workbook-scoped name roundtrips", async () => {
		const wb = createWorkbook(arrayToSheet([[1]]), "Data");
		wb.Workbook = {
			Names: [{ Name: "MyRange", Ref: "Data!$A$1" }],
		};
		const wb2 = await roundtrip(wb);
		const names = wb2.Workbook?.Names;
		expect(names).toBeDefined();
		expect(names!.some((n) => n.Name === "MyRange" && n.Ref === "Data!$A$1")).toBe(true);
	});

	it("sheet-scoped name roundtrips", async () => {
		const wb = createWorkbook(arrayToSheet([[1]]), "Data");
		wb.Workbook = {
			Names: [{ Name: "LocalName", Ref: "Data!$A$1", Sheet: 0 }],
		};
		const wb2 = await roundtrip(wb);
		const names = wb2.Workbook?.Names;
		expect(names).toBeDefined();
		const localName = names!.find((n) => n.Name === "LocalName");
		expect(localName).toBeDefined();
		expect(localName!.Sheet).toBe(0);
	});

	it("multiple defined names roundtrip", async () => {
		const wb = createWorkbook(arrayToSheet([[1, 2]]), "Data");
		wb.Workbook = {
			Names: [
				{ Name: "First", Ref: "Data!$A$1" },
				{ Name: "Second", Ref: "Data!$B$1" },
				{ Name: "Third", Ref: "Data!$A$1:$B$1" },
			],
		};
		const wb2 = await roundtrip(wb);
		expect(wb2.Workbook?.Names).toHaveLength(3);
	});
});

// ---------------------------------------------------------------------------
// 13. Page Margins
// ---------------------------------------------------------------------------
describe("Page Margins", () => {
	it("custom margins roundtrip", async () => {
		const ws = arrayToSheet([[1]]);
		ws["!margins"] = {
			left: 0.5,
			right: 0.5,
			top: 1,
			bottom: 1,
			header: 0.25,
			footer: 0.25,
		};
		const wb2 = await roundtrip(createWorkbook(ws, "S"));
		const m = wb2.Sheets.S["!margins"]!;
		expect(m.left).toBeCloseTo(0.5);
		expect(m.right).toBeCloseTo(0.5);
		expect(m.top).toBeCloseTo(1);
		expect(m.bottom).toBeCloseTo(1);
		expect(m.header).toBeCloseTo(0.25);
		expect(m.footer).toBeCloseTo(0.25);
	});

	it("no margins = undefined on read", async () => {
		const ws = arrayToSheet([[1]]);
		// don't set !margins
		const wb2 = await roundtrip(createWorkbook(ws, "S"));
		expect(wb2.Sheets.S["!margins"]).toBeUndefined();
	});
});

// ---------------------------------------------------------------------------
// 14. Multiple Sheets
// ---------------------------------------------------------------------------
describe("Multiple Sheets", () => {
	it("different data per sheet", async () => {
		const wb = createWorkbook();
		appendSheet(wb, arrayToSheet([["alpha"]]), "A");
		appendSheet(wb, arrayToSheet([["beta"]]), "B");
		const wb2 = await roundtrip(wb);
		expect(sheetToJson(wb2.Sheets.A, { header: 1 })).toStrictEqual([["alpha"]]);
		expect(sheetToJson(wb2.Sheets.B, { header: 1 })).toStrictEqual([["beta"]]);
	});

	it("sheet order preserved", async () => {
		const wb = createWorkbook();
		appendSheet(wb, arrayToSheet([[1]]), "Z");
		appendSheet(wb, arrayToSheet([[2]]), "A");
		appendSheet(wb, arrayToSheet([[3]]), "M");
		const wb2 = await roundtrip(wb);
		expect(wb2.SheetNames).toStrictEqual(["Z", "A", "M"]);
	});

	it("5 sheets roundtrip", async () => {
		const wb = createWorkbook();
		for (let i = 0; i < 5; i++) {
			appendSheet(wb, arrayToSheet([[i]]), "Sheet" + (i + 1));
		}
		const wb2 = await roundtrip(wb);
		expect(wb2.SheetNames).toHaveLength(5);
		for (let i = 0; i < 5; i++) {
			expect(wb2.Sheets["Sheet" + (i + 1)].A1.v).toBe(i);
		}
	});
});

// ---------------------------------------------------------------------------
// 15. Dense Mode
// ---------------------------------------------------------------------------
describe("Dense Mode", () => {
	it("write sparse + read dense", async () => {
		const ws = arrayToSheet([["hello", 42]]);
		const wb = createWorkbook(ws, "S");
		const wb2 = await roundtrip(wb, undefined, { dense: true });
		const data = wb2.Sheets.S["!data"];
		expect(data).toBeDefined();
		expect(data![0]![0]!.v).toBe("hello");
		expect(data![0]![1]!.v).toBe(42);
	});

	it("arrayToSheet with dense: true", async () => {
		const ws = arrayToSheet(
			[
				["a", "b"],
				[1, 2],
			],
			{ dense: true },
		);
		expect(ws["!data"]).toBeDefined();
		const wb2 = await roundtrip(createWorkbook(ws, "S"));
		const rows = sheetToJson(wb2.Sheets.S);
		expect(rows[0].a).toBe(1);
		expect(rows[0].b).toBe(2);
	});

	it("dense data roundtrip back to dense", async () => {
		const ws = arrayToSheet([[100, 200]], { dense: true });
		const wb = createWorkbook(ws, "S");
		const wb2 = await roundtrip(wb, undefined, { dense: true });
		const data = wb2.Sheets.S["!data"];
		expect(data![0]![0]!.v).toBe(100);
		expect(data![0]![1]!.v).toBe(200);
	});
});

// ---------------------------------------------------------------------------
// 16. Unicode
// ---------------------------------------------------------------------------
describe("Unicode", () => {
	it("ASCII sheet name with spaces roundtrips", async () => {
		const wb = createWorkbook(arrayToSheet([[1]]), "My Data");
		const wb2 = await roundtrip(wb);
		expect(wb2.SheetNames).toContain("My Data");
	});

	it("unicode cell values (CJK, accented)", async () => {
		const ws = arrayToSheet([["日本語"], ["café"], ["über"]]);
		const wb2 = await roundtrip(createWorkbook(ws, "S"));
		const rows = sheetToJson<{ A: string }>(wb2.Sheets.S, { header: "A" });
		expect(rows[0].A).toBe("日本語");
		expect(rows[1].A).toBe("café");
		expect(rows[2].A).toBe("über");
	});

	it("XML special characters in cell values", async () => {
		const ws = arrayToSheet([["<tag>&\"quote\"'apos'"]]);
		const wb2 = await roundtrip(createWorkbook(ws, "S"));
		expect(wb2.Sheets.S.A1.v).toBe("<tag>&\"quote\"'apos'");
	});
});

// ---------------------------------------------------------------------------
// 17. sheetRows Limit
// ---------------------------------------------------------------------------
describe("sheetRows Limit", () => {
	it("read only N rows from a large sheet", async () => {
		const data = Array.from({ length: 100 }, (_, i) => [i]);
		const ws = arrayToSheet(data);
		const wb = createWorkbook(ws, "S");
		const wb2 = await roundtrip(wb, undefined, { sheetRows: 10 });
		const rows = sheetToJson(wb2.Sheets.S, { header: 1 });
		expect(rows).toHaveLength(10);
	});

	it("!fullref preserved when sheetRows limits reading", async () => {
		const data = Array.from({ length: 50 }, (_, i) => [i]);
		const ws = arrayToSheet(data);
		const wb = createWorkbook(ws, "S");
		const wb2 = await roundtrip(wb, undefined, { sheetRows: 5 });
		// !fullref preserves the original extent
		const fullref = (wb2.Sheets.S as any)["!fullref"];
		expect(fullref).toBeDefined();
		expect(fullref).toMatch(/A50/);
	});
});

// ---------------------------------------------------------------------------
// 18. bookProps / bookSheets
// ---------------------------------------------------------------------------
describe("bookProps / bookSheets", () => {
	it("bookSheets returns SheetNames only", async () => {
		const wb = createWorkbook(arrayToSheet([[1]]), "Data");
		appendSheet(wb, arrayToSheet([[2]]), "More");
		const wb2 = await roundtrip(wb, undefined, { bookSheets: true });
		expect(wb2.SheetNames).toStrictEqual(["Data", "More"]);
		// Sheets object should not be populated with data
		expect(wb2.Sheets).toBeUndefined();
	});

	it("bookProps returns Props", async () => {
		const wb = createWorkbook(arrayToSheet([[1]]), "S");
		const wb2 = await roundtrip(wb, undefined, { bookProps: true });
		expect(wb2.Props).toBeDefined();
	});

	it("bookSheets + bookProps combined", async () => {
		const wb = createWorkbook(arrayToSheet([[1]]), "S");
		const wb2 = await roundtrip(wb, undefined, { bookSheets: true, bookProps: true });
		expect(wb2.SheetNames).toBeDefined();
		expect(wb2.Props).toBeDefined();
	});
});

// ---------------------------------------------------------------------------
// 19. Large References
// ---------------------------------------------------------------------------
describe("Large References", () => {
	it("cell at column 16383 (XFD) roundtrips", async () => {
		const ws = createSheet();
		const col = 16383; // XFD (0-based)
		const ref = encodeCell({ c: col, r: 0 });
		ws[ref] = { t: "n", v: 99 };
		ws["!ref"] = `A1:${ref}`;
		const wb2 = await roundtrip(createWorkbook(ws, "S"));
		expect(wb2.Sheets.S[ref].v).toBe(99);
	});

	it("cell at row 99999 roundtrips", async () => {
		const ws = createSheet();
		ws.A100000 = { t: "n", v: 77 }; // row 99999 (0-based)
		ws["!ref"] = "A1:A100000";
		const wb2 = await roundtrip(createWorkbook(ws, "S"));
		expect(wb2.Sheets.S.A100000.v).toBe(77);
	});
});

// ---------------------------------------------------------------------------
// 20. Styled XLSX Writing
// ---------------------------------------------------------------------------
describe("Styled XLSX Writing", () => {
	const COLORS = {
		navy: "FF1F4E79",
		blue: "FF2E75B6",
		white: "FFFFFFFF",
		border: "FFB4B4B4",
		totalBg: "FFE2EFDA",
	};

	const titleStyle: CellStyle = {
		font: { name: "Calibri", size: 14, bold: true, color: { argb: COLORS.white } },
		fill: { patternType: "solid", fgColor: { argb: COLORS.navy } },
		alignment: { vertical: "middle" },
	};

	const headerStyle: CellStyle = {
		font: { name: "Calibri", size: 10, bold: true, color: { argb: COLORS.white } },
		fill: { patternType: "solid", fgColor: { argb: COLORS.blue } },
		alignment: { horizontal: "center", vertical: "middle", wrapText: true },
		border: {
			top: { style: "thin", color: { argb: COLORS.border } },
			right: { style: "thin", color: { argb: COLORS.border } },
			bottom: { style: "thin", color: { argb: COLORS.border } },
			left: { style: "thin", color: { argb: COLORS.border } },
		},
	};

	it("writes dynamic styles.xml and worksheet style indexes", async () => {
		const ws = arrayToSheet([
			["Northstar Solar PPA - Q2 2026 Report", null, null, null],
			[],
			["Month", "Expected MWh", "Actual MWh", "Settlement"],
			["Apr 2026", 12400, 12050, -18350],
		]);
		setCellStyle(ws.A1, titleStyle);
		styleRange(ws, "A3:D3", headerStyle);
		setCellStyle(ws.D4, { numFmt: "$#,##0;[Red]-$#,##0" });
		mergeCells(ws, "A1:D1");
		setRowHeight(ws, 0, 30);
		setColumnWidth(ws, 0, 18);
		freezePanes(ws, { ySplit: 1 });

		const bytes = await write(createWorkbook(ws, "Overview"), { type: "array", cellStyles: true });
		const zip = await zipRead(bytes);
		const styles = zipReadString(zip, "xl/styles.xml")!;
		const sheet = zipReadString(zip, "xl/worksheets/sheet1.xml")!;

		expect(styles).toContain('<numFmts count="1">');
		expect(styles).toContain('formatCode="$#,##0;[Red]-$#,##0"');
		expect(styles).toContain('rgb="FF1F4E79"');
		expect(styles).toContain('rgb="FF2E75B6"');
		expect(styles).toContain('style="thin"');
		expect(styles).toContain('wrapText="1"');
		expect(sheet).toMatch(/<c r="A1"[^>]* s="\d+"/);
		expect(sheet).toMatch(/<c r="A3"[^>]* s="\d+"/);
		expect(sheet).toMatch(/<c r="D4"[^>]* s="\d+"/);
		expect(sheet).toContain('<mergeCell ref="A1:D1"/>');
		expect(sheet).toContain('<pane state="frozen" activePane="bottomLeft" ySplit="1" topLeftCell="A2"/>');
	});

	it("roundtrips supported style metadata with cellStyles", async () => {
		const ws = arrayToSheet([["Title"], ["Month", "Settlement"], ["Apr 2026", -18350]]);
		setCellStyle(ws.A1, titleStyle);
		styleRange(ws, "A2:B2", headerStyle);
		setCellStyle(ws.B3, { numFmt: "$#,##0;[Red]-$#,##0" });

		const wb2 = await roundtrip(createWorkbook(ws, "Overview"), { cellStyles: true }, { cellStyles: true });

		expect(wb2.Sheets.Overview.A1.s?.font?.bold).toBe(true);
		expect(wb2.Sheets.Overview.A1.s?.font?.color?.rgb).toBe(COLORS.white);
		expect(wb2.Sheets.Overview.A2.s?.fill?.fgColor?.rgb).toBe(COLORS.blue);
		expect(wb2.Sheets.Overview.A2.s?.border?.top?.style).toBe("thin");
		expect(wb2.Sheets.Overview.A2.s?.alignment?.wrapText).toBe(true);
		expect(wb2.Sheets.Overview.B3.s?.numFmt).toBe("$#,##0;[Red]-$#,##0");
	});

	it("helper APIs support report-style metadata and multiple sheets", async () => {
		const overview = arrayToSheet([
			["Northstar Solar PPA - Q2 2026 Report", null, null, null],
			[],
			["Month", "Expected MWh", "Actual MWh", "Settlement"],
			["Apr 2026", 12400, 12050, -18350],
			["Q2 Total", 39700, 40490, 39370],
		]);
		setCellStyle(overview.A1, titleStyle);
		styleRange(overview, "A3:D3", headerStyle);
		styleRange(overview, "A5:D5", {
			fill: { patternType: "solid", fgColor: { argb: COLORS.totalBg } },
			font: { bold: true },
		});
		mergeCells(overview, "A1:D1");
		setRowHeight(overview, 0, 30);
		setRowHeight(overview, 2, 22);
		setColumnWidth(overview, 0, 18);
		setColumnWidth(overview, 1, 16);
		freezePanes(overview, { ySplit: 1 });

		const details = arrayToSheet([["Project", "Northstar Solar"]]);
		const wb = createWorkbook(overview, "Overview");
		appendSheet(wb, details, "Details");

		const wb2 = await roundtrip(wb, { cellStyles: true }, { cellStyles: true });

		expect(wb2.SheetNames).toStrictEqual(["Overview", "Details"]);
		expect(wb2.Sheets.Overview["!merges"]?.[0]).toStrictEqual({ s: { r: 0, c: 0 }, e: { r: 0, c: 3 } });
		expect(wb2.Sheets.Overview["!rows"]?.[0].hpt).toBe(30);
		expect(wb2.Sheets.Overview["!cols"]?.[0].width).toBe(18);
		expect(wb2.Sheets.Overview["!views"]?.[0].ySplit).toBe(1);
		expect(wb2.Sheets.Overview.A5.s?.fill?.fgColor?.rgb).toBe(COLORS.totalBg);
	});

	it("can write styled empty cells when styleRange creates stubs", async () => {
		const ws = createSheet();
		styleRange(ws, "A1:C1", { fill: { patternType: "solid", fgColor: { rgb: "EDF2F7" } } }, { createCells: true });
		const bytes = await write(createWorkbook(ws, "S"), { type: "array", cellStyles: true });
		const sheet = zipReadString(await zipRead(bytes), "xl/worksheets/sheet1.xml")!;

		expect(sheet).toMatch(/<c r="A1"[^>]* s="\d+"\/>/);
		expect(sheet).toMatch(/<c r="C1"[^>]* s="\d+"\/>/);
	});

	it("does not emit cell style indexes unless cellStyles is enabled", async () => {
		const ws = arrayToSheet([["Styled but disabled"]]);
		setCellStyle(ws.A1, titleStyle);
		const bytes = await write(createWorkbook(ws, "S"), { type: "array" });
		const sheet = zipReadString(await zipRead(bytes), "xl/worksheets/sheet1.xml")!;

		expect(sheet).not.toMatch(/<c r="A1"[^>]* s="\d+"/);
	});
});

// ---------------------------------------------------------------------------
// 21. Edge Cases
// ---------------------------------------------------------------------------
describe("Edge Cases", () => {
	it("empty sheet roundtrips", async () => {
		const ws = createSheet();
		const wb2 = await roundtrip(createWorkbook(ws, "S"));
		expect(wb2.SheetNames).toStrictEqual(["S"]);
	});

	it("sparse data (A1 + Z100 only)", async () => {
		const ws = createSheet();
		ws.A1 = { t: "s", v: "start" };
		ws.Z100 = { t: "s", v: "end" };
		ws["!ref"] = "A1:Z100";
		const wb2 = await roundtrip(createWorkbook(ws, "S"));
		expect(wb2.Sheets.S.A1.v).toBe("start");
		expect(wb2.Sheets.S.Z100.v).toBe("end");
	});

	it("very long string (10000 chars)", async () => {
		const longStr = "x".repeat(10000);
		const ws = arrayToSheet([[longStr]]);
		const wb2 = await roundtrip(createWorkbook(ws, "S"));
		expect(wb2.Sheets.S.A1.v).toBe(longStr);
	});

	it("Infinity written as error", async () => {
		const ws = createSheet();
		ws.A1 = { t: "n", v: Infinity };
		ws["!ref"] = "A1";
		// Infinity is not valid in XLSX; behavior may vary
		// just ensure write+read doesn't crash
		const wb2 = await roundtrip(createWorkbook(ws, "S"));
		expect(wb2.Sheets.S.A1).toBeDefined();
	});

	it("compressed output with compression: true", async () => {
		const ws = arrayToSheet([["hello", "world", 123]]);
		const wb = createWorkbook(ws, "S");
		const uncompressed = await write(wb);
		const compressed = await write(wb, { compression: true });
		// Compressed should be smaller (or at least valid)
		expect(compressed).toBeInstanceOf(Uint8Array);
		expect(compressed[0]).toBe(0x50); // PK magic
		expect(compressed.length).toBeLessThanOrEqual(uncompressed.length);
		// Verify it reads back
		const wb2 = await read(compressed);
		expect(sheetToJson(wb2.Sheets.S, { header: 1 })).toStrictEqual([["hello", "world", 123]]);
	});
});
