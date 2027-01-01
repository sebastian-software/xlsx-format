import type { WorkSheet, Sheet2CSVOpts, Range, CSV2SheetOpts, CellObject } from "../types.js";
import { XlsxError } from "../errors.js";
import { encodeCol, safeDecodeRange } from "../utils/cell.js";
import { clampLargeExportRange } from "../utils/export-range.js";
import { formatCellForOutput, getCellDateTimeFormatKind } from "./format.js";
import { arrayToSheet } from "./aoa.js";
import {
	DEFAULT_MAX_EXPORT_CELLS,
	DEFAULT_MAX_TEXT_CHARS,
	DEFAULT_MAX_IMPORT_CELLS,
	WorksheetCellBudget,
	worksheetOptionLimit,
	XLSX_MAX_COLUMNS,
	XLSX_MAX_ROWS,
} from "../utils/worksheet-budget.js";

/** Regex to match double-quote characters for CSV escaping (doubled inside quoted fields) */
const qreg = /"/g;

function containsSeparatorCharacter(text: string, separator: string): boolean {
	return separator.length > 0 && text.includes(separator.charAt(0));
}

function quoteCsvField(
	text: string,
	fieldSeparator: string,
	recordSeparator: string,
	outputBudget: WorksheetCellBudget,
	forceQuotes?: boolean,
): string {
	outputBudget.check("CSV field character", text.length);
	const firstQuote = text.indexOf('"');
	if (
		forceQuotes ||
		firstQuote !== -1 ||
		text.includes("\r") ||
		text.includes("\n") ||
		containsSeparatorCharacter(text, fieldSeparator) ||
		containsSeparatorCharacter(text, recordSeparator)
	) {
		let length = text.length + 2;
		for (let index = firstQuote; index !== -1; index = text.indexOf('"', index + 1)) {
			++length;
		}
		outputBudget.charge("CSV output character", length);
		return '"' + text.replace(qreg, '""') + '"';
	}
	outputBudget.charge("CSV output character", text.length);
	return text;
}

function escapeFormulaText(txt: string, options: any): string {
	if (options.escapeFormulae === false || txt.length === 0) {
		return txt;
	}
	switch (txt.charCodeAt(0)) {
		case 0x09:
		case 0x0d:
		case 0x2b:
		case 0x2d:
		case 0x3d:
		case 0x40:
			return "'" + txt;
		default:
			return txt;
	}
}

/**
 * Build a single CSV row string from a worksheet row.
 *
 * Handles value quoting (when field/record separators, newlines, or double
 * quotes appear in the text), the special "ID" SYLK-avoidance quoting,
 * formula-only cells, and the `strip`/`blankrows` options.
 *
 * @returns The joined CSV row string, or `null` if the row is blank and blankrows is disabled
 */
function buildCsvRow(
	sheet: WorkSheet,
	range: Range,
	rowIndex: number,
	cols: string[],
	fieldSeparator: string,
	recordSeparator: string,
	rowCount: number,
	options: any,
	outputBudget: WorksheetCellBudget,
	isoDateOutput: boolean,
): string | null {
	let isempty = true;
	const row: string[] = [];
	const denseData = sheet["!data"];
	const denseRow = denseData != null ? denseData[rowIndex] : undefined;
	const rowStr = denseData == null ? String(rowIndex + 1) : "";
	const rawNumbers = !!options.rawNumbers;

	for (let colIdx = range.s.c; colIdx <= range.e.c; ++colIdx) {
		// Skip hidden columns (cols[colIdx] is undefined for hidden ones)
		const colName = cols[colIdx];
		if (!colName) {
			continue;
		}
		const val = denseData != null ? denseRow?.[colIdx] : (sheet[colName + rowStr] as CellObject | undefined);
		let txt = "";
		if (val == null) {
			txt = "";
		} else if (val.v != null) {
			isempty = false;
			let useDateOutput = false;
			if (isoDateOutput) {
				if (val.t === "d") {
					useDateOutput = true;
				} else {
					const fmtKind = getCellDateTimeFormatKind(val, options);
					useDateOutput = fmtKind === "date" || fmtKind === "datetime";
				}
			}
			txt =
				"" + (rawNumbers && val.t === "n" && !useDateOutput ? val.v : formatCellForOutput(val, null, options));
			outputBudget.check("CSV field character", txt.length);
			txt = escapeFormulaText(txt, options);
			txt = quoteCsvField(txt, fieldSeparator, recordSeparator, outputBudget, options.forceQuotes);
			// Quote bare "ID" in the first cell to avoid misdetection as a SYLK file
			if (txt === "ID" && rowCount === 0 && row.length === 0) {
				outputBudget.charge("CSV output character", 2);
				txt = '"ID"';
			}
		} else if (val.f != null && !val.F) {
			// Cell has a formula but no cached value and is not part of an array formula
			isempty = false;
			txt = "=" + val.f;
			outputBudget.check("CSV field character", txt.length);
			txt = escapeFormulaText(txt, options);
			txt = quoteCsvField(txt, fieldSeparator, recordSeparator, outputBudget, options.forceQuotes);
		} else {
			txt = "";
		}
		row.push(txt);
	}
	// Strip trailing empty cells from the row if requested
	if (options.strip) {
		while (row.at(-1) === "") {
			--row.length;
		}
	}
	if (options.blankrows === false && isempty) {
		return null;
	}
	outputBudget.charge("CSV output character", Math.max(0, row.length - 1) * fieldSeparator.length);
	return row.join(fieldSeparator);
}

/**
 * Convert a worksheet to a CSV string.
 *
 * Supports customizable field and record separators, hidden row/column
 * skipping, blank-row suppression, raw number output, and forced quoting.
 *
 * @param sheet - The worksheet to convert
 * @param opts - Optional CSV generation options (FS, RS, skipHidden, strip, blankrows, rawNumbers, forceQuotes)
 * @returns The CSV string representation of the worksheet
 */
export function sheetToCsv(sheet: WorkSheet, opts?: Sheet2CSVOpts): string {
	const out: string[] = [];
	const options: any = opts == null ? {} : opts;
	if (sheet == null || sheet["!ref"] == null) {
		return "";
	}
	const budget = new WorksheetCellBudget(options.maxWorksheetCells, DEFAULT_MAX_EXPORT_CELLS);
	const range = clampLargeExportRange(sheet, safeDecodeRange(sheet["!ref"]), budget);
	if (!range) {
		return "";
	}
	const fieldSeparator = options.FS !== undefined ? options.FS : ",";
	const recordSeparator = options.RS !== undefined ? options.RS : "\n";

	// Build column-letter lookup, skipping hidden columns when skipHidden is set
	const cols: string[] = [];
	const colinfo: any[] = (options.skipHidden && sheet["!cols"]) || [];
	const rowinfo: any[] = (options.skipHidden && sheet["!rows"]) || [];

	for (let colIdx = range.s.c; colIdx <= range.e.c; ++colIdx) {
		if (!(colinfo[colIdx] || {}).hidden) {
			cols[colIdx] = encodeCol(colIdx);
		}
	}

	const outputBudget = new WorksheetCellBudget(options.maxOutputChars, DEFAULT_MAX_TEXT_CHARS, "maxOutputChars");
	const isoDateOutput = options.dateOutput === "iso";
	let rowCount = 0;
	for (let rowIdx = range.s.r; rowIdx <= range.e.r; ++rowIdx) {
		if ((rowinfo[rowIdx] || {}).hidden) {
			continue;
		}
		const row = buildCsvRow(
			sheet,
			range,
			rowIdx,
			cols,
			fieldSeparator,
			recordSeparator,
			rowCount,
			options,
			outputBudget,
			isoDateOutput,
		);
		if (row == null) {
			continue;
		}
		// Prepend the record separator for all rows after the first
		if (row || options.blankrows !== false) {
			if (rowCount) {
				outputBudget.charge("CSV output character", recordSeparator.length);
			}
			out.push((rowCount++ ? recordSeparator : "") + row);
		}
	}
	return out.join("");
}

/**
 * Convert a worksheet to a tab-separated values (TSV) string.
 *
 * This is a convenience wrapper around `sheetToCsv` with tab as the field
 * separator and newline as the record separator.
 *
 * @param sheet - The worksheet to convert
 * @param opts - Optional CSV/TSV generation options (same as `sheetToCsv`)
 * @returns The TSV string representation of the worksheet
 */
export function sheetToTxt(sheet: WorkSheet, opts?: Sheet2CSVOpts): string {
	return sheetToCsv(sheet, { ...opts, FS: "\t", RS: "\n" });
}

/**
 * Parse an RFC 4180 CSV string into a 2D array of values.
 *
 * Handles quoted fields, escaped double-quotes, and newlines within quotes.
 */
function parseCsv(text: string, sep: string, opts: CSV2SheetOpts): any[][] {
	const rows: any[][] = [];
	let row: any[] = [];
	let i = 0;
	const len = text.length;
	let afterSeparator = false;
	let rowActive = false;
	let rowCount = 0;
	const maxRows = worksheetOptionLimit(opts.maxWorksheetRows, XLSX_MAX_ROWS, "maxWorksheetRows");
	const sheetRows = worksheetOptionLimit(opts.sheetRows, 0, "sheetRows");
	const budget = new WorksheetCellBudget(opts.maxWorksheetCells, DEFAULT_MAX_IMPORT_CELLS);

	const beginRow = (): void => {
		if (rowActive) {
			return;
		}
		++rowCount;
		if (rowCount > XLSX_MAX_ROWS) {
			throw new XlsxError("MALFORMED", `CSV data exceeds XLSX row limit ${XLSX_MAX_ROWS}`);
		}
		if (rowCount > maxRows) {
			throw new XlsxError("LIMIT_EXCEEDED", `worksheet row count ${rowCount} exceeds limit ${maxRows}`);
		}
		rowActive = true;
	};
	const pushField = (value: string): void => {
		if (row.length >= XLSX_MAX_COLUMNS) {
			throw new XlsxError("MALFORMED", `CSV row exceeds XLSX column limit ${XLSX_MAX_COLUMNS}`);
		}
		budget.charge("worksheet cell", 1);
		row.push(value);
	};
	const finishRow = (): boolean => {
		beginRow();
		if (row.length === 0) {
			budget.charge("worksheet cell", 1);
		}
		rows.push(row);
		row = [];
		rowActive = false;
		afterSeparator = false;
		return sheetRows > 0 && rows.length >= sheetRows;
	};

	const sepCode = sep.length > 0 ? sep.charCodeAt(0) : -1;
	const singleCharSep = sep.length === 1;

	while (i < len) {
		beginRow();
		const ch = text.charCodeAt(i);
		if (ch === 34) {
			// Quoted field: slice contiguous spans between escaped quotes
			i++; // skip opening quote
			let segStart = i;
			let parts: string[] | null = null;
			let val = "";
			while (i < len) {
				const qIdx = text.indexOf('"', i);
				if (qIdx === -1) {
					if (parts) {
						parts.push(text.slice(segStart));
						val = parts.join("");
					} else {
						val = text.slice(segStart);
					}
					i = len;
					break;
				}
				if (qIdx + 1 < len && text.charCodeAt(qIdx + 1) === 34) {
					// Escaped double-quote
					if (!parts) {
						parts = [];
					}
					parts.push(text.slice(segStart, qIdx + 1));
					i = qIdx + 2;
					segStart = i;
				} else {
					// Closing quote
					if (parts) {
						parts.push(text.slice(segStart, qIdx));
						val = parts.join("");
					} else {
						val = text.slice(segStart, qIdx);
					}
					i = qIdx + 1;
					break;
				}
			}
			pushField(val);
			afterSeparator = false;
			// After closing quote, expect separator, newline, or end
			if (i < len && (singleCharSep ? text.charCodeAt(i) === sepCode : text[i] === sep)) {
				i++;
				afterSeparator = true;
			} else if (i < len && (text.charCodeAt(i) === 13 || text.charCodeAt(i) === 10)) {
				if (text.charCodeAt(i) === 13 && i + 1 < len && text.charCodeAt(i + 1) === 10) {
					i++;
				}
				i++;
				if (finishRow()) {
					return rows;
				}
			}
		} else if (singleCharSep ? ch === sepCode : text[i] === sep) {
			pushField("");
			i++;
			afterSeparator = true;
		} else if (ch === 13 || ch === 10) {
			if (afterSeparator) {
				pushField("");
			}
			if (ch === 13 && i + 1 < len && text.charCodeAt(i + 1) === 10) {
				i++;
			}
			i++;
			if (finishRow()) {
				return rows;
			}
		} else {
			// Unquoted field: scan to next separator or newline and slice once
			const start = i;
			if (singleCharSep) {
				while (i < len) {
					const c = text.charCodeAt(i);
					if (c === sepCode || c === 13 || c === 10) {
						break;
					}
					i++;
				}
			} else {
				while (i < len && text[i] !== sep && text.charCodeAt(i) !== 13 && text.charCodeAt(i) !== 10) {
					i++;
				}
			}
			pushField(text.slice(start, i));
			afterSeparator = false;
			if (i < len && (singleCharSep ? text.charCodeAt(i) === sepCode : text[i] === sep)) {
				i++;
				afterSeparator = true;
			} else if (i < len && (text.charCodeAt(i) === 13 || text.charCodeAt(i) === 10)) {
				if (text.charCodeAt(i) === 13 && i + 1 < len && text.charCodeAt(i + 1) === 10) {
					i++;
				}
				i++;
				if (finishRow()) {
					return rows;
				}
			}
		}
	}
	if (afterSeparator) {
		pushField("");
	}
	if (row.length > 0) {
		finishRow();
	}

	return rows;
}

/** Try to coerce a string value to a number or boolean */
function coerceValue(val: string): string | number | boolean {
	if (val === "") {
		return val;
	}
	if (val === "TRUE" || val === "true") {
		return true;
	}
	if (val === "FALSE" || val === "false") {
		return false;
	}
	const num = Number(val);
	if (val.length > 0 && !isNaN(num) && isFinite(num)) {
		return num;
	}
	return val;
}

/**
 * Parse a CSV string into a WorkSheet, ignoring one leading UTF-8 BOM.
 *
 * @param text - CSV text to parse
 * @param opts - Optional: { FS: field separator (default ",") }
 * @returns A WorkSheet with the parsed data
 */
export function csvToSheet(text: string, opts?: CSV2SheetOpts): WorkSheet {
	if (text.charCodeAt(0) === 0xfeff) {
		text = text.slice(1);
	}
	const sep = (opts && opts.FS) || ",";
	const rows = parseCsv(text, sep, opts || {});
	// Keep blank records visible in the worksheet by giving them a stub cell.
	const data: any[][] = rows.map((row) => (row.length === 0 ? [null] : row.map((value) => coerceValue(value))));
	return arrayToSheet(data, { sheetStubs: true });
}
