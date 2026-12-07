import { elementText, firstElement, scanElements, scanTags } from "../xml/scan.js";
import {
	BErr,
	RBErr,
	type WorkSheet,
	type CellObject,
	type Range,
	type ColInfo,
	type MarginInfo,
	type SheetView,
} from "../types.js";
import { XlsxError } from "../errors.js";
import { parseXmlTag, XML_HEADER } from "../xml/parser.js";
import { unescapeXml, escapeXml } from "../xml/escape.js";
import { writeXmlElement } from "../xml/writer.js";
import { XMLNS_main, RELS as RELTYPE } from "../xml/namespaces.js";
import { assertXmlCountWithinLimit, assertXmlPartLimits, DEFAULT_MAX_WORKSHEET_ROWS } from "../xml/limits.js";
import { safeDecodeRange, encodeRange, encodeCell, decodeCell, worksheetCells } from "../utils/cell.js";
import { formatNumber, getDateTimeFormatKind } from "../ssf/format.js";
import { workbookNumberFormat } from "../ssf/table.js";
import { dateToSerialNumber, serialNumberToDate } from "../utils/date.js";
import { safeRichTextXml, parseStringItem, type SST, type XLString } from "./shared-strings.js";
import type { StylesData } from "./styles.js";
import { getCellStyleIndex, getStyleFromXf } from "./styles.js";
import { addRelationship, type Relationships } from "../opc/relationships.js";
import { rangeCellCount } from "../utils/export-range.js";
import {
	DEFAULT_MAX_EXPORT_CELLS,
	DEFAULT_MAX_IMPORT_CELLS,
	DEFAULT_MAX_TEXT_CHARS,
	WorksheetCellBudget,
	worksheetOptionLimit,
	XLSX_MAX_COLUMNS,
	XLSX_MAX_ROWS,
} from "../utils/worksheet-budget.js";
import { shiftFormulaStr } from "./formula.js";

/** Regex patterns for extracting various worksheet XML elements */
const mergecregex = /<(?:\w+:)?mergeCell ref=["'][A-Z0-9:]+['"]\s*[/]?>/g;
const dimregex = /"(\w*:\w*)"/;
const colregex = /<(?:\w+:)?col\b[^<>]*[/]?>/g;
const marginregex = /<(?:\w+:)?pageMargins[^<>]*\/>/g;

/** Parse the <dimension> element to set the sheet reference range */
function parseWorksheetXml_dim(ws: WorkSheet, s: string): void {
	const d = safeDecodeRange(s);
	if (d.s.r <= d.e.r && d.s.c <= d.e.c && d.s.r >= 0 && d.s.c >= 0) {
		ws["!ref"] = encodeRange(d);
	}
}

/** Parse <pageMargins> attributes with defaults matching Excel's standard margins */
function parseWorksheetXml_margins(tag: Record<string, any>): MarginInfo {
	const margin = (value: unknown, fallback: number): number => {
		const parsed = typeof value === "string" ? parseFloat(value) : Number(value);
		return Number.isFinite(parsed) ? parsed : fallback;
	};
	return {
		left: margin(tag.left, 0.7),
		right: margin(tag.right, 0.7),
		top: margin(tag.top, 0.75),
		bottom: margin(tag.bottom, 0.75),
		header: margin(tag.header, 0.3),
		footer: margin(tag.footer, 0.3),
	};
}

function parseWorksheetXml_error(value: string | null): string | number {
	if (value === null) {
		return "";
	}
	const token = unescapeXml(value);
	return Object.hasOwn(RBErr, token) ? RBErr[token] : token;
}

function serializeWorksheetXml_error(value: unknown): string {
	if (typeof value === "number") {
		return BErr[value] ?? String(value);
	}
	return typeof value === "string" ? value : "";
}

/** Parse <autoFilter> element extracting the filter reference range */
function parseWorksheetXml_autofilter(data: string, opts?: any): { ref: string } {
	const tag = parseXmlTag(data, undefined, undefined, opts);
	return { ref: unescapeXml(tag.ref ?? "") };
}

/** Parse <col> elements to populate column width and hidden state */
function parseWorksheetXml_cols(columns: ColInfo[], cols: string[], budget: WorksheetCellBudget, opts?: any): void {
	for (let i = 0; i < cols.length; ++i) {
		const tag = parseXmlTag(cols[i], undefined, undefined, opts);
		if (!tag.min || !tag.max) {
			continue;
		}
		// min/max are 1-based column indices in the XML
		if (!/^[1-9]\d*$/.test(tag.min) || !/^[1-9]\d*$/.test(tag.max)) {
			throw new XlsxError("MALFORMED", "Invalid worksheet column range: min and max must be positive integers");
		}
		const min = Number(tag.min) - 1;
		const max = Number(tag.max) - 1;
		if (!Number.isSafeInteger(min) || !Number.isSafeInteger(max) || max < min || max >= XLSX_MAX_COLUMNS) {
			throw new XlsxError("MALFORMED", "Invalid worksheet column range: range exceeds XLSX worksheet bounds");
		}
		budget.charge("worksheet cell", max - min + 1);
		const width = tag.width ? parseFloat(tag.width) : undefined;
		const hidden = tag.hidden === "1";
		for (let j = min; j <= max; ++j) {
			if (!columns[j]) {
				columns[j] = {};
			}
			if (width !== undefined) {
				columns[j].width = width;
			}
			if (hidden) {
				columns[j].hidden = true;
			}
		}
	}
}

function parseWorksheetXml_views(data: string, opts?: any): SheetView[] | undefined {
	const match = firstElement(data, "sheetView");
	if (!match) {
		return undefined;
	}
	const viewContent = data.slice(match.contentStart, match.contentEnd);
	const pane = firstElement(viewContent, "pane");
	if (!pane) {
		return undefined;
	}
	const tag = parseXmlTag(viewContent.slice(pane.start, pane.contentStart), undefined, undefined, opts);
	if (tag.state !== "frozen") {
		return undefined;
	}
	const view: SheetView = { state: "frozen" };
	if (tag.xSplit) {
		view.xSplit = parseFloat(tag.xSplit);
	}
	if (tag.ySplit) {
		view.ySplit = parseFloat(tag.ySplit);
	}
	if (tag.topLeftCell) {
		view.topLeftCell = unescapeXml(tag.topLeftCell);
	}
	if (tag.activePane === "topRight" || tag.activePane === "bottomLeft" || tag.activePane === "bottomRight") {
		view.activePane = tag.activePane;
	}
	return [view];
}

/** Parse <hyperlink> elements and attach link objects to the corresponding cells */
function parseWorksheetXml_hlinks(
	s: WorkSheet,
	data: string,
	rels: Relationships,
	budget: WorksheetCellBudget,
	opts?: any,
): void {
	const dense = s["!data"] != null;
	for (const token of scanTags(data)) {
		if (token.closing || token.name !== "hyperlink") {
			continue;
		}
		const tag = parseXmlTag(data.slice(token.start, token.end), undefined, undefined, opts);
		if (!tag.ref) {
			continue;
		}
		// Hyperlinks can span a range of cells
		if (!/^[A-Z]+[1-9]\d*(?::[A-Z]+[1-9]\d*)?$/.test(tag.ref)) {
			throw new XlsxError("MALFORMED", "Invalid worksheet hyperlink range");
		}
		const rng = safeDecodeRange(tag.ref);
		if (
			rng.s.r < 0 ||
			rng.s.c < 0 ||
			rng.e.r < rng.s.r ||
			rng.e.c < rng.s.c ||
			rng.e.r >= XLSX_MAX_ROWS ||
			rng.e.c >= XLSX_MAX_COLUMNS
		) {
			throw new XlsxError("MALFORMED", "Invalid worksheet hyperlink range: range exceeds XLSX worksheet bounds");
		}
		if (opts.sheetRows > 0 && rng.s.r >= opts.sheetRows) {
			continue;
		}
		const endRow = opts.sheetRows > 0 ? Math.min(rng.e.r, opts.sheetRows - 1) : rng.e.r;
		const cells = (endRow - rng.s.r + 1) * (rng.e.c - rng.s.c + 1);
		budget.charge("worksheet cell", cells);
		const ids = rels["!id"];
		const relationship = tag.id && ids && Object.hasOwn(ids, tag.id) ? ids[tag.id] : undefined;
		const base = relationship?.Target ?? "";
		const locationLength = tag.location == null ? 0 : tag.location.length + 1;
		opts.textBudget.charge(
			"worksheet hyperlink character",
			cells * (base.length + locationLength + (tag.tooltip?.length ?? 0)),
		);
		const target = tag.location == null ? base : base + "#" + unescapeXml(tag.location);
		const tooltip = tag.tooltip == null ? undefined : unescapeXml(tag.tooltip);
		for (let R = rng.s.r; R <= endRow; ++R) {
			for (let C = rng.s.c; C <= rng.e.c; ++C) {
				const addr = encodeCell({ r: R, c: C });
				let cell: CellObject | undefined;
				if (dense) {
					if (!s["!data"]![R]) {
						s["!data"]![R] = [];
					}
					cell = s["!data"]![R]![C];
				} else {
					cell = s[addr] as CellObject | undefined;
				}
				if (!cell) {
					cell = { t: "z", v: undefined } as any;
					if (dense) {
						s["!data"]![R]![C] = cell;
					} else {
						s[addr] = cell;
					}
				}
				cell!.l = tooltip === undefined ? { Target: target } : { Target: target, Tooltip: tooltip };
			}
		}
	}
}

/** Regex to match <c> (cell) elements, capturing inner content */
const cellReferenceRegex = /^([A-Z]+)([1-9]\d*)$/;

function parseWorksheetCellColumn(ref: string, expectedRow: number): number {
	const match = cellReferenceRegex.exec(ref);
	if (!match) {
		throw new XlsxError("MALFORMED", "Invalid worksheet cell reference");
	}
	const row = Number(match[2]) - 1;
	if (!Number.isSafeInteger(row) || row < 0 || row >= XLSX_MAX_ROWS) {
		throw new XlsxError("MALFORMED", "Invalid worksheet cell row: value exceeds XLSX worksheet bounds");
	}
	if (row !== expectedRow) {
		throw new XlsxError("MALFORMED", "Invalid worksheet cell reference: row does not match containing row");
	}
	let column = 0;
	for (const letter of match[1]) {
		column = 26 * column + (letter.charCodeAt(0) - 64);
	}
	column -= 1;
	if (!Number.isSafeInteger(column) || column < 0 || column >= XLSX_MAX_COLUMNS) {
		throw new XlsxError("MALFORMED", "Invalid worksheet cell column: value exceeds XLSX worksheet bounds");
	}
	return column;
}

/**
 * Parse the <sheetData> XML into cell objects within the worksheet.
 * Processes rows and cells, handling all cell types (string, number, boolean, etc.).
 */
function parseSheetData(
	sdata: string,
	s: WorkSheet,
	opts: any,
	refguess: Range,
	_themes: any,
	styles: StylesData | undefined,
	wb: any,
	budget: WorksheetCellBudget,
	maxWorksheetRows: number,
): void {
	const dense = s["!data"] != null;
	const date1904 = wb?.WBProps?.date1904;
	let rowCount = 0;
	const sharedFormulas = new Map<string, { formula: string; origin: string }>();
	const pendingSharedFormulas: { cell: CellObject; ref: string; si: string }[] = [];
	const unresolvedSharedFormulaIds = new Set<string>();
	const expandFormula = (master: { formula: string; origin: string }, ref: string): string => {
		const textBudget: WorksheetCellBudget = opts.textBudget;
		textBudget.charge("expanded formula character", master.formula.length);
		const origin = decodeCell(master.origin);
		const target = decodeCell(ref);
		const formula = shiftFormulaStr(master.formula, { r: target.r - origin.r, c: target.c - origin.c });
		textBudget.charge("expanded formula character", Math.max(0, formula.length - master.formula.length));
		return formula;
	};

	for (const row of scanElements(sdata, "row")) {
		assertXmlCountWithinLimit("worksheet row", ++rowCount, maxWorksheetRows);
		const rowTag = parseXmlTag(sdata.slice(row.start, row.contentStart), undefined, undefined, opts);
		const rowStr = sdata.slice(row.contentStart, row.contentEnd);
		// Row numbers in XML are 1-based
		const R = parseInt(rowTag.r, 10) - 1;
		if (!Number.isSafeInteger(R) || R < 0 || R >= XLSX_MAX_ROWS) {
			throw new XlsxError("MALFORMED", "Invalid worksheet row index: value exceeds XLSX worksheet bounds");
		}

		const rowIsWithinLimit = !opts.sheetRows || R < opts.sheetRows;
		// Extract row properties (height, hidden) only for retained rows.
		if (rowIsWithinLimit && (rowTag.ht !== undefined || rowTag.hidden !== undefined)) {
			if (!s["!rows"]) {
				s["!rows"] = [];
			}
			if (!s["!rows"][R]) {
				s["!rows"][R] = {};
			}
			if (rowTag.ht !== undefined) {
				const hpt = parseFloat(rowTag.ht);
				if (Number.isFinite(hpt)) {
					s["!rows"][R].hpt = hpt;
				}
			}
			if (rowTag.hidden === "1") {
				s["!rows"][R].hidden = true;
			}
		}

		// Skipped rows are not materialized. If a retained cell references a
		// shared-formula master later in the sheet, scan only until those masters
		// are found and count every inspected cell against the safety limit.
		if (!rowIsWithinLimit) {
			if (opts.cellFormula !== false && unresolvedSharedFormulaIds.size > 0) {
				for (const skippedCell of scanElements(rowStr, "c")) {
					budget.charge("worksheet cell", 1);
					const skippedCellTag = parseXmlTag(
						rowStr.slice(skippedCell.start, skippedCell.contentStart),
						undefined,
						undefined,
						opts,
					);
					const skippedRef = skippedCellTag.r;
					const skippedCellValue = rowStr.slice(skippedCell.contentStart, skippedCell.contentEnd);
					const skippedFormula = firstElement(skippedCellValue, "f");
					if (!skippedRef || !skippedFormula || skippedFormula.contentStart === skippedFormula.contentEnd) {
						continue;
					}
					parseWorksheetCellColumn(skippedRef, R);
					if (skippedFormula.contentEnd - skippedFormula.contentStart > 8192 * 8) {
						throw new XlsxError("LIMIT_EXCEEDED", "Worksheet formula exceeds the 8,192-character limit");
					}
					const skippedFormulaTag = parseXmlTag(
						skippedCellValue.slice(skippedFormula.start, skippedFormula.contentStart),
						undefined,
						undefined,
						opts,
					);
					if (skippedFormulaTag.t !== "shared" || skippedFormulaTag.si == null) {
						continue;
					}
					const si = String(skippedFormulaTag.si);
					if (!unresolvedSharedFormulaIds.has(si)) {
						continue;
					}
					const formula = unescapeXml(
						skippedCellValue.slice(skippedFormula.contentStart, skippedFormula.contentEnd),
					);
					if (formula.length > 8192) {
						throw new XlsxError("LIMIT_EXCEEDED", "Worksheet formula exceeds the 8,192-character limit");
					}
					sharedFormulas.set(si, {
						formula,
						origin: skippedRef,
					});
					unresolvedSharedFormulaIds.delete(si);
					if (unresolvedSharedFormulaIds.size === 0) {
						break;
					}
				}
			}
			continue;
		}

		// Parse cells in this row
		for (const cellMatch of scanElements(rowStr, "c")) {
			budget.charge("worksheet cell", 1);
			const cellTag = parseXmlTag(
				rowStr.slice(cellMatch.start, cellMatch.contentStart),
				undefined,
				undefined,
				opts,
			);
			const ref = cellTag.r;
			if (!ref) {
				continue;
			}

			const C = parseWorksheetCellColumn(ref, R);

			// Expand the guessed range to include this cell
			if (R < refguess.s.r) {
				refguess.s.r = R;
			}
			if (R > refguess.e.r) {
				refguess.e.r = R;
			}
			if (C < refguess.s.c) {
				refguess.s.c = C;
			}
			if (C > refguess.e.c) {
				refguess.e.c = C;
			}

			// t = cell type attribute: s(shared string), str(formula string), inlineStr, b(boolean), e(error), d(date), n(number/default)
			const cellType = cellTag.t || "n";
			// s = style index
			const cellStyle = cellTag.s ? parseInt(cellTag.s, 10) : 0;
			const cellValue = rowStr.slice(cellMatch.contentStart, cellMatch.contentEnd);

			let cell: CellObject;

			// Extract <v> (value), <f> (formula), and <is> (inline string) sub-elements
			const v = elementText(cellValue, "v") ?? null;
			const fMatch = firstElement(cellValue, "f");
			const preserveFormula = fMatch != null && opts.cellFormula !== false;

			switch (cellType) {
				case "s": // shared string - value is an index into the SST
					if (v !== null) {
						const idx = parseInt(v, 10);
						cell = { t: "s", v: "" };
						// Store SST index for later resolution via resolveSharedStrings()
						(cell as any)._sstIdx = idx;
					} else {
						cell = { t: "z" };
					}
					break;
				case "str": // formula result that is a string
					cell = { t: "s", v: v ? unescapeXml(v) : "" };
					break;
				case "inlineStr": {
					const inlineText = elementText(cellValue, "is");
					if (inlineText !== undefined) {
						const inlineString = parseStringItem(inlineText, opts);
						cell = { t: "s", v: inlineString.t };
						if (inlineString.r !== undefined) {
							cell.r = inlineString.r;
						}
						if (inlineString.h !== undefined) {
							cell.h = inlineString.h;
						}
					} else {
						cell = { t: "s", v: "" };
					}
					break;
				}
				case "b": // boolean
					cell = { t: "b", v: v === "1" };
					break;
				case "e": // error
					cell = { t: "e", v: parseWorksheetXml_error(v) };
					(cell as any).w = v === null ? "" : unescapeXml(v);
					break;
				case "d": // ISO 8601 date string
					if (v) {
						cell = { t: "d", v: new Date(v) };
					} else {
						cell = { t: "z" };
					}
					break;
				default: // "n" (number) or unrecognized
					if (v !== null) {
						cell = { t: "n", v: parseFloat(v) };
					} else {
						if (!preserveFormula && !opts.sheetStubs) {
							continue;
						}
						cell = preserveFormula ? { t: "n" } : { t: "z" };
					}
					break;
			}

			// Apply style reference from the cellXf table
			if (styles) {
				const xf = styles.CellXf[cellStyle];
				if (xf) {
					const numberFormat = workbookNumberFormat(xf.numFmtId, styles.NumberFmt);
					if (cellStyle > 0 || xf.numFmtId !== 0) {
						cell.XF = { numFmtId: xf.numFmtId, numFmt: numberFormat };
					}
					if (opts.cellStyles) {
						const style = getStyleFromXf(styles, cellStyle);
						if (style) {
							cell.s = style;
						}
					}
					if (opts.cellNF) {
						if (numberFormat) {
							cell.z = numberFormat;
						}
					}
				}
			}

			// Extract formula
			if (fMatch && opts.cellFormula !== false) {
				const fTag = parseXmlTag(
					cellValue.slice(fMatch.start, fMatch.contentStart),
					undefined,
					undefined,
					opts,
				);
				const formula = fMatch.selfClosing
					? undefined
					: unescapeXml(cellValue.slice(fMatch.contentStart, fMatch.contentEnd));
				if (formula && formula.length > 8192) {
					throw new XlsxError("LIMIT_EXCEEDED", "Worksheet formula exceeds the 8,192-character limit");
				}
				if (fTag.t === "shared" && fTag.si != null) {
					const si = String(fTag.si);
					if (formula) {
						cell.f = formula;
						sharedFormulas.set(si, { formula, origin: ref });
						unresolvedSharedFormulaIds.delete(si);
					} else {
						const master = sharedFormulas.get(si);
						if (master) {
							cell.f = expandFormula(master, ref);
						} else {
							pendingSharedFormulas.push({ cell, ref, si });
							unresolvedSharedFormulaIds.add(si);
						}
					}
				} else if (formula !== undefined) {
					cell.f = formula;
				}
				if (fTag.t === "array" && fTag.ref) {
					cell.F = unescapeXml(fTag.ref); // Array formula range
					const cellMetadata = cellTag.cm ? opts.xlmeta?.Cell?.[Number(cellTag.cm) - 1] : undefined;
					cell.D = fTag.dt === "1" || cellMetadata?.type === "XLDAPR";
				}
			}

			// Format the cell value as display text
			if (cell.t === "n") {
				const numFmtId = cell.XF?.numFmtId ?? 0;
				const nfmt = cell.z || cell.XF?.numFmt || workbookNumberFormat(numFmtId, styles?.NumberFmt);
				if (opts.cellText !== false && typeof cell.v === "number") {
					if (nfmt) {
						try {
							cell.w = formatNumber(nfmt, cell.v, { date1904, dateNF: opts.dateNF });
						} catch {}
					}
				}
				opts.textBudget.charge("formatted worksheet character", cell.w?.length ?? 0);
				// Date typing is independent from display-text generation.
				if (opts.cellDates && cell.XF) {
					const fmtKind = typeof nfmt === "string" ? getDateTimeFormatKind(nfmt) : "none";
					if (fmtKind !== "none" && fmtKind !== "time" && typeof cell.v === "number") {
						cell.t = "d";
						cell.v = serialNumberToDate(cell.v, date1904);
					}
				}
			}

			// Store cell in dense or sparse mode
			if (dense) {
				if (!s["!data"]![R]) {
					s["!data"]![R] = [];
				}
				s["!data"]![R][C] = cell;
			} else {
				s[ref] = cell;
			}
		}
	}

	for (const pending of pendingSharedFormulas) {
		const master = sharedFormulas.get(pending.si);
		if (!master) {
			continue;
		}
		pending.cell.f = expandFormula(master, pending.ref);
	}
}

/**
 * Resolve shared string references in a worksheet by replacing SST index
 * placeholders with actual string values from the shared string table.
 *
 * @param s - Worksheet whose cells may contain _sstIdx placeholders
 * @param sst - Parsed Shared String Table
 * @param opts - Options controlling HTML output (cellHTML)
 */
export function resolveSharedStrings(s: WorkSheet, sst: SST, opts: any): void {
	const resolveCell = (cell: CellObject | undefined): void => {
		if (!cell || (cell as any)._sstIdx === undefined) {
			return;
		}
		const idx = (cell as any)._sstIdx;
		delete (cell as any)._sstIdx;
		if (sst[idx]) {
			opts.textBudget?.charge(
				"referenced worksheet string character",
				(sst[idx].t?.length ?? 0) +
					(sst[idx].r?.length ?? 0) +
					(opts.cellHTML !== false ? (sst[idx].h?.length ?? 0) : 0),
			);
			cell.v = sst[idx].t;
			if (opts.cellHTML !== false && sst[idx].h) {
				cell.h = sst[idx].h;
			}
			if (sst[idx].r) {
				cell.r = sst[idx].r;
			}
		}
	};
	for (const { cell } of worksheetCells(s)) {
		resolveCell(cell);
	}
}

/**
 * Parse a worksheet XML file into a WorkSheet object.
 *
 * Extracts dimensions, columns, cell data, merges, hyperlinks, autofilter,
 * margins, and legacy drawing references from the sheet XML.
 *
 * @param data - Raw XML string of the sheet file (e.g. sheet1.xml)
 * @param opts - Parsing options (dense, sheetRows, cellHTML, cellDates, etc.)
 * @param _idx - Sheet index (unused, reserved)
 * @param rels - Relationships for resolving hyperlink targets
 * @param wb - Parsed workbook properties (for date1904 flag)
 * @param _themes - Theme data (reserved for theme color resolution)
 * @param styles - Parsed styles data for number format resolution
 * @returns Parsed WorkSheet object
 */
export function parseWorksheetXml(
	data: string,
	opts?: any,
	_idx?: number,
	rels?: Relationships,
	wb?: any,
	_themes?: any,
	styles?: StylesData,
): WorkSheet {
	if (!data) {
		return {};
	}
	if (!opts) {
		opts = {};
	}
	opts.sheetRows = worksheetOptionLimit(opts.sheetRows, 0, "sheetRows");
	const maxWorksheetRows = worksheetOptionLimit(
		opts.maxWorksheetRows,
		DEFAULT_MAX_WORKSHEET_ROWS,
		"maxWorksheetRows",
	);
	assertXmlPartLimits("worksheet.xml", data, opts);
	if (!rels) {
		rels = { "!id": {} };
	}

	const s: WorkSheet = opts.dense ? { "!data": [] } : {};
	const budget: WorksheetCellBudget =
		opts.sheetCellBudget ?? new WorksheetCellBudget(opts.maxWorksheetCells, DEFAULT_MAX_IMPORT_CELLS);
	opts = {
		...opts,
		textBudget:
			opts.textBudget ??
			new WorksheetCellBudget(opts.maxWorkbookTextChars, DEFAULT_MAX_TEXT_CHARS, "maxWorkbookTextChars"),
	};
	// Start with an inverted range that will be narrowed as cells are found
	const refguess: Range = { s: { r: 2000000, c: 2000000 }, e: { r: 0, c: 0 } };

	// Split the XML at the <sheetData> section for efficient parsing
	let data1 = "";
	let data2 = "";
	const sdMatch = firstElement(data, "sheetData");
	if (sdMatch) {
		data1 = data.slice(0, sdMatch.start); // Content before sheetData
		data2 = data.slice(sdMatch.end); // Content after sheetData
	} else {
		data1 = data2 = data;
	}

	// Dimension
	const ridx = (data1.match(/<(?:\w*:)?dimension/) || ({ index: -1 } as any)).index;
	if (ridx > 0) {
		const ref = data1.slice(ridx, ridx + 50).match(dimregex);
		if (ref && !opts.nodim) {
			parseWorksheetXml_dim(s, ref[1]);
		}
	}

	// Columns
	const columns: ColInfo[] = [];
	if (opts.cellStyles) {
		const cols = data1.match(colregex);
		if (cols) {
			parseWorksheetXml_cols(columns, cols, budget, opts);
		}
		const views = parseWorksheetXml_views(data1, opts);
		if (views) {
			s["!views"] = views;
		}
	}

	// SheetData (cells)
	if (sdMatch) {
		parseSheetData(
			data.slice(sdMatch.contentStart, sdMatch.contentEnd),
			s,
			opts,
			refguess,
			_themes,
			styles,
			wb,
			budget,
			maxWorksheetRows,
		);
	}

	// AutoFilter
	const afilter = firstElement(data2, "autoFilter");
	if (afilter) {
		s["!autofilter"] = parseWorksheetXml_autofilter(data2.slice(afilter.start, afilter.contentStart), opts);
	}

	// Merged cells
	const merges: Range[] = [];
	const _merge = data2.match(mergecregex);
	if (_merge) {
		for (let i = 0; i < _merge.length; ++i) {
			// Extract the ref attribute value after the '=' and opening quote
			merges[i] = safeDecodeRange(_merge[i].slice(_merge[i].indexOf("=") + 2));
		}
	}

	// Hyperlinks
	parseWorksheetXml_hlinks(s, data2, rels, budget, opts);

	// Page margins
	const margins = data2.match(marginregex);
	if (margins) {
		s["!margins"] = parseWorksheetXml_margins(parseXmlTag(margins[0], undefined, undefined, opts));
	}

	// Legacy drawing reference (for VML comment shapes)
	const legm = data2.match(/legacyDrawing r:id="(.*?)"/);
	if (legm) {
		(s as any)["!legrel"] = legm[1];
	}

	// If nodim mode, start range from (0,0)
	if (opts.nodim) {
		refguess.s.c = refguess.s.r = 0;
	}
	// Set !ref from the guessed range if not already set by <dimension>
	if (!s["!ref"] && refguess.e.c >= refguess.s.c && refguess.e.r >= refguess.s.r) {
		s["!ref"] = encodeRange(refguess);
	}
	// Clamp to sheetRows limit
	if (opts.sheetRows > 0 && s["!ref"]) {
		const tmpref = safeDecodeRange(s["!ref"]);
		if (opts.sheetRows <= tmpref.e.r) {
			tmpref.e.r = opts.sheetRows - 1;
			if (tmpref.e.r > refguess.e.r) {
				tmpref.e.r = refguess.e.r;
			}
			if (tmpref.e.r < tmpref.s.r) {
				tmpref.s.r = tmpref.e.r;
			}
			if (tmpref.e.c > refguess.e.c) {
				tmpref.e.c = refguess.e.c;
			}
			if (tmpref.e.c < tmpref.s.c) {
				tmpref.s.c = tmpref.e.c;
			}
			// Save original full range before clamping
			(s as any)["!fullref"] = s["!ref"];
			s["!ref"] = encodeRange(tmpref);
		}
	}
	if (columns.length > 0) {
		s["!cols"] = columns;
	}
	if (merges.length > 0) {
		s["!merges"] = merges;
	}

	return s;
}

/** Generate <mergeCells> XML from an array of merge ranges */
function writeWorksheetXml_merges(merges: Range[]): string {
	if (merges.length === 0) {
		return "";
	}
	const lines = ['<mergeCells count="' + merges.length + '">'];
	for (let i = 0; i < merges.length; ++i) {
		rangeCellCount(merges[i], "worksheet merge");
		lines.push(writeXmlElement("mergeCell", null, { ref: encodeRange(merges[i]) }));
	}
	lines.push("</mergeCells>");
	return lines.join("");
}

function getFrozenPaneTopLeftCell(view: SheetView): string | undefined {
	if (view.topLeftCell) {
		return view.topLeftCell;
	}
	const xSplit = view.xSplit || 0;
	const ySplit = view.ySplit || 0;
	if (xSplit <= 0 && ySplit <= 0) {
		return undefined;
	}
	return encodeCell({ r: ySplit, c: xSplit });
}

function getFrozenPaneActivePane(view: SheetView): "topRight" | "bottomLeft" | "bottomRight" {
	if (view.activePane) {
		return view.activePane;
	}
	if (view.xSplit && view.ySplit) {
		return "bottomRight";
	}
	return view.xSplit ? "topRight" : "bottomLeft";
}

function writeWorksheetXml_sheetViews(ws: WorkSheet, idx: number): string {
	const view = ws["!views"]?.find(
		(item) => item?.state === "frozen" && ((item.xSplit || 0) > 0 || (item.ySplit || 0) > 0),
	);
	const attrs = idx === 0 ? ' tabSelected="1"' : "";
	if (!view) {
		return '<sheetViews><sheetView workbookViewId="0"' + attrs + "/></sheetViews>";
	}
	const paneAttrs: Record<string, string> = { state: "frozen", activePane: getFrozenPaneActivePane(view) };
	if (view.xSplit) {
		paneAttrs.xSplit = String(view.xSplit);
	}
	if (view.ySplit) {
		paneAttrs.ySplit = String(view.ySplit);
	}
	const topLeftCell = getFrozenPaneTopLeftCell(view);
	if (topLeftCell) {
		paneAttrs.topLeftCell = topLeftCell;
	}
	const pane = writeXmlElement("pane", null, paneAttrs);
	const selection = writeXmlElement("selection", null, { pane: paneAttrs.activePane });
	return '<sheetViews><sheetView workbookViewId="0"' + attrs + ">" + pane + selection + "</sheetView></sheetViews>";
}

/** Add a string cell to the workbook-wide shared string table and return its index. */
function addSharedString(
	cell: CellObject,
	richText: string | undefined,
	opts: { Strings: SST; revStrings: Map<string, number> },
): number {
	const text = String(cell.v);
	const key = richText === undefined ? "t\0" + text : "r\0" + richText;
	const existing = opts.revStrings.get(key);
	opts.Strings.Count = (opts.Strings.Count || 0) + 1;
	if (existing !== undefined) {
		return existing;
	}

	const entry: XLString = { t: text };
	if (richText !== undefined) {
		entry.r = richText;
	}
	const index = opts.Strings.length;
	opts.Strings.push(entry);
	opts.Strings.Unique = (opts.Strings.Unique || 0) + 1;
	opts.revStrings.set(key, index);
	return index;
}

/**
 * Write a worksheet as XML.
 *
 * Serializes cell data, row properties, column definitions, merged cells,
 * autofilter, hyperlinks, and page margins into a complete sheet XML document.
 *
 * @param ws - WorkSheet to serialize
 * @param opts - Write options (cellDates, etc.)
 * @param _idx - Sheet index (0-based), used to set tabSelected on the first sheet
 * @param rels - Worksheet relationships, populated with external hyperlinks
 * @param _wb - WorkBook reference (reserved)
 * @returns Complete worksheet XML string
 */
export function writeWorksheetXml(ws: WorkSheet, opts: any, _idx: number, rels: Relationships, _wb: any): string {
	const budget = new WorksheetCellBudget(
		opts.maxWorksheetCells,
		DEFAULT_MAX_EXPORT_CELLS,
		"maxWorksheetCells",
		opts.workbookCellBudget,
	);
	const outputBudget: WorksheetCellBudget =
		opts.outputBudget ?? new WorksheetCellBudget(opts.maxOutputChars, DEFAULT_MAX_TEXT_CHARS, "maxOutputChars");
	const stringWorkBudget: WorksheetCellBudget = opts.stringWorkBudget ?? outputBudget;
	const lines: string[] = [];
	const hyperlinks: string[] = [];
	const hyperlinkIds = new Map<string, number>();
	const append = (line: string): void => {
		outputBudget.charge("XLSX output character", line.length);
		lines.push(line);
	};
	append(XML_HEADER);
	append(
		writeXmlElement("worksheet", null, {
			xmlns: XMLNS_main[0],
			"xmlns:r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
		}),
	);

	const rows = new Map<number, { col: number; cell: CellObject }[]>();
	let maxRow = -1;
	let maxCol = -1;
	const declared = ws["!ref"] ? safeDecodeRange(ws["!ref"]) : undefined;
	if (declared) {
		rangeCellCount(declared, "worksheet export range");
	}
	let minRow = declared?.s.r ?? XLSX_MAX_ROWS;
	let minCol = declared?.s.c ?? XLSX_MAX_COLUMNS;
	for (const { r, c, cell } of worksheetCells(ws)) {
		budget.charge("worksheet export cell", 1);
		const hasHyperlink = typeof cell.l?.Target === "string" && cell.l.Target.length > 0;
		const inRange = declared && r >= declared.s.r && r <= declared.e.r && c >= declared.s.c && c <= declared.e.c;
		if (!hasHyperlink && (!inRange || (cell.t === "z" && getCellStyleIndex(opts, cell) == null))) {
			continue;
		}
		let cells = rows.get(r);
		if (!cells) {
			rows.set(r, (cells = []));
		}
		cells.push({ col: c, cell });
		minRow = Math.min(minRow, r);
		minCol = Math.min(minCol, c);
		maxRow = Math.max(maxRow, r);
		maxCol = Math.max(maxCol, c);
	}
	const effectiveRef = maxRow < 0 ? "A1" : encodeRange({ s: { r: minRow, c: minCol }, e: { r: maxRow, c: maxCol } });
	append(writeXmlElement("dimension", null, { ref: effectiveRef }));
	append(writeWorksheetXml_sheetViews(ws, _idx));

	append('<sheetFormatPr defaultRowHeight="15"/>');

	// Column definitions
	if (ws["!cols"]) {
		const columnIndexes = Object.keys(ws["!cols"])
			.map(Number)
			.filter((index) => Number.isSafeInteger(index) && index >= 0 && ws["!cols"]![index])
			.sort((a, b) => a - b);
		if (columnIndexes.some((index) => index >= XLSX_MAX_COLUMNS)) {
			throw new XlsxError(
				"INVALID_ARGUMENT",
				`Worksheet column metadata exceeds XLSX column limit ${XLSX_MAX_COLUMNS}`,
			);
		}
		budget.charge("worksheet column metadata", columnIndexes.length);
		append("<cols>");
		for (const i of columnIndexes) {
			const col = ws["!cols"][i];
			const attrs: Record<string, string> = {
				min: String(i + 1), // 1-based
				max: String(i + 1),
			};
			attrs.width = Number.isFinite(col.width) ? String(col.width) : "9.140625";
			if (col.hidden) {
				attrs.hidden = "1";
			}
			attrs.customWidth = "1";
			append(writeXmlElement("col", null, attrs));
		}
		append("</cols>");
	}

	append("<sheetData>");

	const appendRow = (rowIdx: number, rowCells: string[]): void => {
		const rowInfo = ws["!rows"]?.[rowIdx];
		const hasFiniteHeight = rowInfo != null && Number.isFinite(rowInfo.hpt);
		const hasMetadata = hasFiniteHeight || rowInfo?.hidden === true;
		if (rowCells.length === 0 && !hasMetadata) {
			return;
		}
		let rowTag = '<row r="' + (rowIdx + 1) + '"'; // 1-based row number
		if (rowInfo) {
			if (hasFiniteHeight) {
				rowTag += ' ht="' + rowInfo.hpt + '" customHeight="1"';
			}
			if (rowInfo.hidden === true) {
				rowTag += ' hidden="1"';
			}
		}
		rowTag += ">";
		append(rowTag);
		lines.push(rowCells.join(""));
		append("</row>");
	};
	const rowMetadataIndexes = Object.keys(ws["!rows"] ?? {})
		.map(Number)
		.filter((rowIdx) => Number.isSafeInteger(rowIdx) && rowIdx >= 0 && ws["!rows"]?.[rowIdx])
		.sort((a, b) => a - b);
	if (rowMetadataIndexes.some((rowIdx) => rowIdx >= XLSX_MAX_ROWS)) {
		throw new XlsxError("INVALID_ARGUMENT", `Worksheet row metadata exceeds XLSX row limit ${XLSX_MAX_ROWS}`);
	}
	budget.charge("worksheet row metadata", rowMetadataIndexes.length);
	const rowIndexes = new Set([...rows.keys(), ...rowMetadataIndexes]);
	for (const rowIdx of [...rowIndexes].sort((a, b) => a - b)) {
		const row_cells: string[] = [];
		const cells = rows.get(rowIdx) ?? [];
		cells.sort((a, b) => a.col - b.col);
		for (const { col: colIdx, cell } of cells) {
			const styleIndex = getCellStyleIndex(opts, cell);
			const addr = encodeCell({ r: rowIdx, c: colIdx });
			const link = cell.l;
			const target = link?.Target;
			if (typeof target === "string" && target) {
				const tooltip = typeof link?.Tooltip === "string" ? link.Tooltip : undefined;
				const size = target.length + (tooltip?.length ?? 0);
				outputBudget.check("XLSX hyperlink character", size);
				if (opts.stringWorkBudget) {
					stringWorkBudget.charge("XLSX hyperlink character", size);
				}

				const attributes: Record<string, string> = { ref: addr };
				const fragment = target.indexOf("#");
				if (fragment >= 0) {
					attributes.location = target.slice(fragment + 1);
				}
				if (fragment !== 0) {
					const externalTarget = fragment < 0 ? target : target.slice(0, fragment);
					let id = hyperlinkIds.get(externalTarget);
					if (id === undefined) {
						id = addRelationship(rels, -1, externalTarget, RELTYPE.HLINK);
						hyperlinkIds.set(externalTarget, id);
					}
					attributes["r:id"] = "rId" + id;
				}
				if (tooltip !== undefined) {
					attributes.tooltip = tooltip;
				}
				const xml = writeXmlElement("hyperlink", null, attributes);
				outputBudget.charge("XLSX output character", xml.length);
				hyperlinks.push(xml);
			}
			let cellValueStr = "";
			let cellTypeAttr = "";
			let cellValueTag = "v";
			const text = cell.t === "s" ? String(cell.v) : "";
			if (cell.t === "s") {
				const size = text.length + (typeof cell.r === "string" ? cell.r.length : 0);
				if (!opts.bookSST || cell.f) {
					outputBudget.check(
						"XLSX string character",
						Math.max(text.length, typeof cell.r === "string" ? cell.r.length : 0),
					);
				}
				if (opts.stringWorkBudget) {
					stringWorkBudget.charge("XLSX string character", size);
				} else {
					stringWorkBudget.check("XLSX string character", size);
				}
			}
			const richText = cell.t === "s" && !cell.f ? safeRichTextXml(cell.r, text) : undefined;

			switch (cell.t) {
				case "b":
					cellValueStr = cell.v ? "1" : "0";
					cellTypeAttr = "b";
					break;
				case "n":
					if (cell.v == null) {
						break;
					}
					if (typeof cell.v !== "number") {
						throw new XlsxError("INVALID_ARGUMENT", "Invalid numeric worksheet cell " + addr);
					}
					if (Number.isFinite(cell.v)) {
						cellValueStr = String(cell.v);
					} else {
						cellTypeAttr = "e";
						cellValueStr = Number.isNaN(cell.v) ? "#NUM!" : "#DIV/0!";
					}
					break;
				case "e":
					cellValueStr = escapeXml(serializeWorksheetXml_error(cell.v));
					cellTypeAttr = "e";
					break;
				case "d":
					if (!(cell.v instanceof Date) || !Number.isFinite(cell.v.getTime())) {
						throw new XlsxError("INVALID_ARGUMENT", "Invalid date worksheet cell " + addr);
					}
					if (opts.cellDates) {
						cellValueStr = cell.v.toISOString();
						cellTypeAttr = "d";
					} else {
						// Convert date to serial number for non-cellDates mode
						cellValueStr = String(dateToSerialNumber(cell.v, _wb?.Workbook?.WBProps?.date1904));
					}
					break;
				case "s":
					if (!cell.f && opts.bookSST) {
						cellValueStr = String(addSharedString(cell, richText, opts));
						cellTypeAttr = "s";
					} else if (!cell.f && richText !== undefined) {
						cellValueStr = richText;
						cellTypeAttr = "inlineStr";
						cellValueTag = "is";
					} else {
						cellValueStr = escapeXml(text);
						cellTypeAttr = "str"; // Formula result or plain inline value
					}
					break;
			}

			let cellXml = '<c r="' + addr + '"';
			if (cellTypeAttr) {
				cellXml += ' t="' + cellTypeAttr + '"';
			}
			if (styleIndex != null && styleIndex > 0) {
				cellXml += ' s="' + styleIndex + '"';
			}
			if (cell.D) {
				cellXml += ' cm="1"';
			}
			if (!cell.f && cellValueStr === "") {
				cellXml += "/>";
				outputBudget.charge("XLSX output character", cellXml.length);
				row_cells.push(cellXml);
				continue;
			}
			cellXml += ">";
			if (cell.f) {
				const formula = cell.f;
				const ref = cell.F;
				if (typeof formula !== "string" || (ref != null && typeof ref !== "string")) {
					throw new XlsxError("INVALID_ARGUMENT", "Invalid worksheet formula at " + addr);
				}
				outputBudget.check("worksheet formula character", formula.length + (ref?.length ?? 0));
				cellXml += writeXmlElement("f", escapeXml(formula), ref ? { ref, t: "array" } : null);
			}
			if (cellValueStr !== "") {
				cellXml += "<" + cellValueTag + ">" + cellValueStr + "</" + cellValueTag + ">";
			}
			cellXml += "</c>";
			outputBudget.charge("XLSX output character", cellXml.length);
			row_cells.push(cellXml);
		}
		appendRow(rowIdx, row_cells);
	}

	append("</sheetData>");

	// AutoFilter
	if (ws["!autofilter"]) {
		append(writeXmlElement("autoFilter", null, { ref: ws["!autofilter"].ref }));
	}

	// Merged cells
	if (ws["!merges"] && ws["!merges"].length > 0) {
		budget.charge("worksheet merge metadata", ws["!merges"].length);
		append(writeWorksheetXml_merges(ws["!merges"]));
	}

	if (hyperlinks.length > 0) {
		append("<hyperlinks>");
		lines.push(hyperlinks.join(""));
		append("</hyperlinks>");
	}

	// Page margins
	if (ws["!margins"]) {
		const margins = ws["!margins"];
		append(
			writeXmlElement("pageMargins", null, {
				left: String(margins.left ?? 0.7),
				right: String(margins.right ?? 0.7),
				top: String(margins.top ?? 0.75),
				bottom: String(margins.bottom ?? 0.75),
				header: String(margins.header ?? 0.3),
				footer: String(margins.footer ?? 0.3),
			}),
		);
	}

	const legacyDrawing = Object.values(rels?.["!id"] || {}).find((relationship) => relationship.Type === RELTYPE.VML);
	if (legacyDrawing) {
		append(writeXmlElement("legacyDrawing", null, { "r:id": legacyDrawing.Id }));
	}

	append("</worksheet>");
	// Convert self-closing <worksheet .../> to opening tag <worksheet ...>
	lines[1] = lines[1].replace("/>", ">");
	return lines.join("");
}
