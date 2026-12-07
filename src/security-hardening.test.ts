import { describe, expect, it } from "vitest";
import {
	appendSheet,
	arrayToSheet,
	createWorkbook,
	formatNumber,
	jsonToSheet,
	read,
	sheetToCsv,
	sheetToFormulae,
	sheetToHtml,
	sheetToJson,
	sheetToTxt,
	write,
	type WorkSheet,
} from "./index.js";
import { parseStylesXml } from "./xlsx/styles.js";
import { parseWorkbookXml, writeWorkbookXml } from "./xlsx/workbook.js";
import { unescapeXml } from "./xml/escape.js";

describe("spreadsheet resource limits", () => {
	it("bounds repeated text in CSV, TSV, HTML, and formula lists", () => {
		const sheet = arrayToSheet([["shared text", "shared text"]]);
		const options = { maxOutputChars: 20 };
		expect(() => sheetToCsv(sheet, options)).toThrow(/exceeds limit/);
		expect(() => sheetToTxt(sheet, options)).toThrow(/exceeds limit/);
		expect(() => sheetToFormulae(sheet, options)).toThrow(/exceeds limit/);
		expect(() => sheetToHtml(sheet, { header: "", footer: "", maxOutputChars: 80 })).toThrow(/exceeds limit/);
		expect(sheetToCsv(sheet, { maxOutputChars: 23 })).toBe("shared text,shared text");
	});

	it("bounds the generated keys for duplicate worksheet headers", () => {
		const sheet = arrayToSheet([
			["label", "label"],
			[1, 2],
		]);
		expect(sheetToJson(sheet, { maxOutputChars: 12 })).toStrictEqual([{ label: 1, label_1: 2 }]);
		expect(() => sheetToJson(sheet, { maxOutputChars: 11 })).toThrow(/JSON header character count/);
	});

	it("accounts for the origin before extending caller-provided headers", () => {
		const header = ["first"];
		expect(() => jsonToSheet([{ second: 2 }], { origin: "XFD1", header })).toThrow(/column limit/);
		expect(header).toStrictEqual(["first"]);
		expect(jsonToSheet([{ first: 1 }], { origin: "XFD1", header }).XFD2?.v).toBe(1);
	});

	it("limits the total XLSX cell work across sheets", async () => {
		const workbook = createWorkbook(arrayToSheet([[1, 2]]), "First");
		appendSheet(workbook, arrayToSheet([[3, 4]]), "Second");
		await expect(write(workbook, { cellStyles: true, maxWorkbookCells: 3 })).rejects.toMatchObject({
			code: "LIMIT_EXCEEDED",
		});
		const bytes = await write(workbook, { maxWorkbookCells: 4 });
		await expect(read(bytes, { maxWorkbookCells: 3 })).rejects.toMatchObject({ code: "LIMIT_EXCEEDED" });
		const restored = await read(bytes, { maxWorkbookCells: 4 });
		expect(restored.Sheets.Second.B1?.v).toBe(4);
	});

	it("uses stored cells when writing styled dense sheets", async () => {
		const sheet: WorkSheet = { "!data": [], "!ref": "A1:XFD1048576" };
		sheet["!data"]![1_048_575] = [];
		sheet["!data"]![1_048_575][16_383] = { t: "n", v: 42, z: '0.0" units"' };
		const bytes = await write(createWorkbook(sheet, "Data"), { cellStyles: true, maxWorksheetCells: 1 });
		const result = await read(bytes, { cellStyles: true });
		expect(result.Sheets.Data.XFD1048576).toMatchObject({ v: 42, w: "42.0 units" });
	});
});

describe("workbook format isolation", () => {
	it("keeps local formats out of subsequent formatting calls", () => {
		const builtIn = formatNumber(14, 30);
		const styles = parseStylesXml(
			'<styleSheet><numFmts><numFmt numFmtId="14" formatCode="0.0"/></numFmts></styleSheet>',
		);
		expect(styles.NumberFmt[14]).toBe("0.0");
		expect(formatNumber(14, 30)).toBe(builtIn);
	});

	it("handles small engineering notation values and limits format length", () => {
		expect(formatNumber("#0.0E+0", 0.5)).toBe("50.0E-2");
		expect(formatNumber("##0.0E+0", -0.5)).toBe("-500.0E-3");
		expect(() => formatNumber("0".repeat(256), 42)).toThrow(/Number format exceeds/);
	});
});

describe("markup round trips", () => {
	it("round trips workbook attributes with XML punctuation", () => {
		const workbook = createWorkbook(arrayToSheet([[1]]), "A & B");
		workbook.Workbook = {
			WBProps: { CodeName: 'Sales "A" & B' },
			Names: [{ Name: "Total", Comment: 'West & "East" <All>', Ref: "'A & B'!$A$1" }],
		};
		const restored = parseWorkbookXml(writeWorkbookXml(workbook));
		expect(restored.WBProps.CodeName).toBe(workbook.Workbook.WBProps?.CodeName);
		expect(restored.Names[0]).toMatchObject(workbook.Workbook.Names![0]);
		expect(restored.Sheets[0].name).toBe("A & B");
	});

	it("keeps CDATA and adjacent encoded text distinct", () => {
		expect(unescapeXml("&amp;<![CDATA[&lt;]]>&lt;")).toBe("&&lt;<");
	});
});
