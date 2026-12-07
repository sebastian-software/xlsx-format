import type { WorkSheet, AOA2SheetOpts, Range, Sheet2JSONOpts } from "../types.js";
import { XlsxError } from "../errors.js";
import { decodeCell, encodeCol, encodeRange, safeDecodeRange } from "../utils/cell.js";
import { dateToSerialNumber, localToUtc } from "../utils/date.js";
import { formatNumber } from "../ssf/format.js";
import { formatTable } from "../ssf/table.js";
import { sheetToJson } from "./json.js";

/**
 * Add an array-of-arrays to an existing worksheet, or create a new one.
 *
 * Each inner array represents a row, and each element within it a cell value.
 * Supports dense and sparse storage modes, origin offsets, date handling,
 * and automatic type detection (number, boolean, string, date, error).
 *
 * @param worksheet - An existing worksheet to append to, or `null` to create a new one
 * @param data - The array-of-arrays containing raw cell values
 * @param opts - Optional settings (origin, dense, dateNF, cellDates, UTC, date1904, nullError, sheetStubs)
 * @returns The updated or newly created worksheet
 */
export function addArrayToSheet(worksheet: WorkSheet | null, data: any[][], opts?: AOA2SheetOpts): WorkSheet {
	const options = opts || {};
	const dense = worksheet ? worksheet["!data"] != null : !!options.dense;
	const ws: WorkSheet = worksheet || (dense ? { "!data": [] } : {});
	if (dense && !ws["!data"]) {
		ws["!data"] = [];
	}

	// Determine the insertion origin (top-left cell for the data)
	let originRow = 0,
		originCol = 0;
	if (ws && options.origin != null) {
		if (typeof options.origin === "number") {
			originRow = options.origin;
		} else {
			const parsedOrigin = typeof options.origin === "string" ? decodeCell(options.origin) : options.origin;
			originRow = parsedOrigin.r;
			originCol = parsedOrigin.c;
		}
	}

	// Initialize range with sentinel values that will be narrowed during iteration
	const range: Range = { s: { c: 10000000, r: 10000000 }, e: { c: 0, r: 0 } };
	if (ws["!ref"]) {
		// Merge with the existing range so we don't shrink the sheet
		const existingRange = safeDecodeRange(ws["!ref"]);
		range.s.c = existingRange.s.c;
		range.s.r = existingRange.s.r;
		range.e.c = Math.max(range.e.c, existingRange.e.c);
		range.e.r = Math.max(range.e.r, existingRange.e.r);
		// origin of -1 means "append after the last row"
		if (originRow === -1) {
			range.e.r = originRow = ws["!ref"] ? existingRange.e.r + 1 : 0;
		}
	} else {
		range.s.c = range.e.c = range.s.r = range.e.r = 0;
		// On an empty sheet, append starts at the first row rather than row -1.
		if (originRow === -1) {
			originRow = 0;
		}
	}

	const isFreshSheet = worksheet == null;
	const denseData = dense ? ws["!data"]! : null;
	const colNames: string[] = [];
	const getColName = (col: number): string => {
		let name = colNames[col];
		if (name === undefined) {
			name = encodeCol(col);
			colNames[col] = name;
		}
		return name;
	};
	const defaultDateFmt = options.dateNF || formatTable[14];
	const useUtc = !!options.UTC;
	const useCellDates = !!options.cellDates;
	const useDate1904 = !!options.date1904;
	const useNullError = !!options.nullError;
	const useSheetStubs = !!options.sheetStubs;

	let seen = false;
	for (let rowIdx = 0; rowIdx < data.length; ++rowIdx) {
		const rowData = data[rowIdx];
		if (!rowData) {
			continue;
		}
		if (!Array.isArray(rowData)) {
			throw new XlsxError("INVALID_ARGUMENT", "arrayToSheet expects an array of arrays");
		}
		const targetRow = originRow + rowIdx;
		const rowStr = dense ? "" : String(targetRow + 1);
		let denseRow = dense ? denseData![targetRow] : undefined;
		for (let colIdx = 0; colIdx < rowData.length; ++colIdx) {
			const rawValue = rowData[colIdx];
			if (rawValue === undefined) {
				continue;
			}
			const targetCol = originCol + colIdx;

			// Expand the tracked range to include this cell
			if (range.s.r > targetRow) {
				range.s.r = targetRow;
			}
			if (range.s.c > targetCol) {
				range.s.c = targetCol;
			}
			if (range.e.r < targetRow) {
				range.e.r = targetRow;
			}
			if (range.e.c < targetCol) {
				range.e.c = targetCol;
			}
			seen = true;

			let cell: any;
			// If the value is a plain object (not an array or Date), treat it as a pre-built cell object
			if (rawValue && typeof rawValue === "object" && !Array.isArray(rawValue) && !(rawValue instanceof Date)) {
				cell = rawValue;
			} else {
				cell = { v: rawValue, t: "" };
				// Array values encode [value, formula]
				if (Array.isArray(cell.v)) {
					cell.f = rawValue[1];
					cell.v = cell.v[0];
				}
				if (cell.v === null) {
					if (cell.f) {
						cell.t = "n";
					} else if (useNullError) {
						cell.t = "e";
						cell.v = 0;
					} else if (!useSheetStubs) {
						continue;
					} else {
						cell.t = "z";
					}
				} else if (typeof cell.v === "number") {
					if (isFinite(cell.v)) {
						cell.t = "n";
					} else if (isNaN(cell.v)) {
						cell.t = "e";
						cell.v = 0x0f; // #VALUE! error code
					} else {
						cell.t = "e";
						cell.v = 0x07; // #DIV/0! error code
					}
				} else if (typeof cell.v === "boolean") {
					cell.t = "b";
				} else if (cell.v instanceof Date) {
					cell.z = defaultDateFmt; // default short date format
					if (!useUtc) {
						cell.v = localToUtc(cell.v);
					}
					if (useCellDates) {
						cell.t = "d";
						cell.w = formatNumber(cell.z, dateToSerialNumber(cell.v, useDate1904));
					} else {
						// Store dates as serial numbers by default
						cell.t = "n";
						cell.v = dateToSerialNumber(cell.v, useDate1904);
						cell.w = formatNumber(cell.z, cell.v);
					}
				} else {
					cell.t = "s";
				}
			}

			if (dense) {
				if (!denseRow) {
					denseRow = [];
					denseData![targetRow] = denseRow;
				}
				if (!isFreshSheet) {
					const existingCell = denseRow[targetCol];
					if (existingCell?.z && !cell.z) {
						cell.z = existingCell.z;
					}
				}
				denseRow[targetCol] = cell;
			} else {
				const addr = getColName(targetCol) + rowStr;
				if (!isFreshSheet) {
					const existingCell = ws[addr];
					if (existingCell?.z && !cell.z) {
						cell.z = existingCell.z;
					}
				}
				ws[addr] = cell;
			}
		}
	}
	// Only write the ref if we actually saw data (sentinel check: 10000000 > max valid column)
	if (seen && range.s.c < 10400000) {
		ws["!ref"] = encodeRange(range);
	}
	return ws;
}

/**
 * Create a new worksheet from an array-of-arrays.
 *
 * This is a convenience wrapper around `addArrayToSheet` that always creates
 * a fresh worksheet.
 *
 * @param data - The array-of-arrays containing raw cell values
 * @param opts - Optional settings (same as `addArrayToSheet`)
 * @returns A new worksheet populated with the given data
 */
export function arrayToSheet(data: any[][], opts?: AOA2SheetOpts): WorkSheet {
	return addArrayToSheet(null, data, opts);
}

/**
 * Convert a worksheet to an array-of-arrays.
 *
 * This is a convenience wrapper around `sheetToJson(sheet, { header: 1 })`
 * that mirrors `arrayToSheet` for callers that prefer explicit conversion
 * pairs.
 *
 * @param sheet - The worksheet to convert
 * @param opts - Optional conversion settings, except `header` which is fixed to array output
 * @returns A two-dimensional array of worksheet values
 */
export function sheetToArray<T = unknown>(sheet: WorkSheet, opts?: Omit<Sheet2JSONOpts, "header">): T[][] {
	return sheetToJson<T[]>(sheet, { ...opts, header: 1 });
}
