import type { WorkSheet, Sheet2JSONOpts, JSON2SheetOpts, CellObject, Range } from "../types.js";
import { XlsxError } from "../errors.js";
import { decodeCell, encodeCol, encodeRow, encodeRange, safeDecodeRange, getCell } from "../utils/cell.js";
import { dateToSerialNumber, serialNumberToDate, utcToLocal, localToUtc } from "../utils/date.js";
import { clampLargeExportRange } from "../utils/export-range.js";
import {
	DEFAULT_MAX_EXPORT_CELLS,
	DEFAULT_MAX_IMPORT_CELLS,
	DEFAULT_MAX_TEXT_CHARS,
	WorksheetCellBudget,
	XLSX_MAX_COLUMNS,
	XLSX_MAX_ROWS,
} from "../utils/worksheet-budget.js";
import { isDateFormat } from "../ssf/format.js";
import { formatTable } from "../ssf/table.js";
import { formatCell, formatCellForOutput, getCellDateTimeFormatKind } from "./format.js";

function setRowValue(row: any, key: any, value: any): void {
	if (key === "__proto__" || key === "constructor" || key === "prototype") {
		Object.defineProperty(row, key, { value, enumerable: true, configurable: true, writable: true });
	} else {
		row[key] = value;
	}
}

/**
 * Build a single JSON row object (or array) from a worksheet row.
 *
 * Reads each cell in the row, converts its value based on type (handling dates,
 * errors, booleans, etc.), and populates the output row keyed by column headers.
 *
 * @returns An object containing the built `row` and an `isempty` flag
 */
function buildJsonRow(
	sheet: WorkSheet,
	range: Range,
	rowIndex: number,
	header: number,
	headers: any[],
	colNames: string[] | null,
	options: any,
	raw: boolean,
	isoDateOutput: boolean,
	convertToLocal: boolean,
): { row: any; isempty: boolean } {
	const defval = options.defval;
	const hasRawNumbers = typeof options.rawNumbers === "boolean";
	const rawNumbers = options.rawNumbers;
	let isempty = true;
	// header===1 means output as arrays (numeric indices), otherwise as objects
	const row: any = header === 1 ? [] : {};

	const denseData = sheet["!data"];
	const denseRow = denseData != null ? denseData[rowIndex] : undefined;
	const rowStr = denseData == null ? String(rowIndex + 1) : "";
	for (let colIdx = range.s.c; colIdx <= range.e.c; ++colIdx) {
		const val =
			denseData != null ? denseRow?.[colIdx] : (sheet[colNames![colIdx] + rowStr] as CellObject | undefined);
		if (val == null || val.t === undefined) {
			// No cell: use default value if provided, otherwise skip
			if (defval === undefined) {
				continue;
			}
			if (headers[colIdx] != null) {
				setRowValue(row, headers[colIdx], defval);
			}
			continue;
		}
		let cellValue: any = val.v;
		// Formula cells may legitimately omit their cached numeric result. Treat
		// them as blank before date-like number formats attempt serial conversion.
		if (val.t === "n" && cellValue == null && (val.f != null || val.F != null)) {
			if (defval !== undefined && headers[colIdx] != null) {
				setRowValue(row, headers[colIdx], defval);
				isempty = false;
			}
			continue;
		}
		let fmtKind: string | undefined;
		switch (val.t) {
			case "z": // stub/blank cell
				if (cellValue == null) {
					break;
				}
				continue;
			case "e": // error cell
				// Error code 0 (#NULL!) maps to null; other codes to undefined
				cellValue = cellValue === 0 ? null : undefined;
				break;
			case "s": // string
			case "b": // boolean
				break;
			case "n": {
				// Number may actually represent a date if the format is date-like.
				fmtKind = getCellDateTimeFormatKind(val, options);
				if (fmtKind === "none" || fmtKind === "time") {
					break;
				}
				// Number format indicates a date; convert serial number to JS Date
				cellValue = serialNumberToDate(cellValue as number, options.date1904);
				if (typeof cellValue === "number") {
					break;
				}
			}
			/* falls through */
			case "d": // date
				if (convertToLocal) {
					cellValue = utcToLocal(cellValue instanceof Date ? cellValue : new Date(cellValue));
				}
				break;
			default:
				throw new XlsxError("INVALID_ARGUMENT", "unrecognized type " + val.t);
		}
		const headerKey = headers[colIdx];
		if (headerKey != null) {
			if (cellValue == null) {
				if (val.t === "e" && cellValue === null) {
					setRowValue(row, headerKey, null);
				} else if (defval !== undefined) {
					setRowValue(row, headerKey, defval);
				} else if (raw && cellValue === null) {
					setRowValue(row, headerKey, null);
				} else {
					continue;
				}
			} else {
				// Use raw value when rawNumbers/raw is set, otherwise format for display
				const useRaw = val.t === "n" && hasRawNumbers ? rawNumbers : raw;
				let useDateOutput = false;
				if (isoDateOutput) {
					if (val.t === "d") {
						useDateOutput = true;
					} else if (val.t === "n") {
						useDateOutput = fmtKind === "date" || fmtKind === "datetime";
					}
				}
				setRowValue(
					row,
					headerKey,
					useDateOutput || !useRaw
						? formatCellForOutput(val, useDateOutput ? cellValue : undefined, options)
						: cellValue,
				);
			}
			if (cellValue != null) {
				isempty = false;
			}
		}
	}
	// A worksheet column can use the same name as the source-row metadata.
	if (header !== 1 && !Object.hasOwn(row, "__rowNum__")) {
		Object.defineProperty(row, "__rowNum__", { value: rowIndex, enumerable: false });
	}
	return { row, isempty };
}

/**
 * Convert a worksheet to an array of JSON objects (or arrays).
 *
 * The first row is used as header keys by default. Supports multiple header
 * modes (raw arrays, column-letter keys, custom headers), range overrides,
 * hidden row/column skipping, blank-row handling, and date conversion.
 * Object rows expose the zero-based source row as non-enumerable `__rowNum__`
 * metadata unless a worksheet column supplies that property.
 *
 * @param sheet - The worksheet to convert
 * @param opts - Optional conversion options (header, range, raw, rawNumbers, defval, blankrows, skipHidden, dateNF, UTC)
 * @returns An array of row objects (or arrays when `header: 1`)
 */
export function sheetToJson<T = any>(sheet: WorkSheet, opts?: Sheet2JSONOpts): T[] {
	if (sheet == null || sheet["!ref"] == null) {
		return [];
	}
	let header = 0,
		offset = 1;
	const headers: any[] = [];
	const options: any = opts || {};
	const range = options.range != null ? options.range : sheet["!ref"];

	// Determine header mode:
	//   0 = use first row values as keys (default)
	//   1 = raw array output (numeric indices)
	//   2 = column letters as keys ("A", "B", ...)
	//   3 = caller-supplied header array
	if (options.header === 1) {
		header = 1;
	} else if (options.header === "A") {
		header = 2;
	} else if (Array.isArray(options.header)) {
		header = 3;
	} else if (options.header == null) {
		header = 0;
	}

	const budget = new WorksheetCellBudget(options.maxWorksheetCells, DEFAULT_MAX_EXPORT_CELLS);
	let decodedRange: Range;
	switch (typeof range) {
		case "string":
			decodedRange = safeDecodeRange(range);
			break;
		case "number":
			// Numeric range means "start from this row"
			if (!Number.isSafeInteger(range) || range < 0 || range >= XLSX_MAX_ROWS) {
				throw new XlsxError(
					"INVALID_ARGUMENT",
					"Invalid worksheet JSON range: row must be a non-negative safe integer",
				);
			}
			decodedRange = safeDecodeRange(sheet["!ref"]);
			if (range > decodedRange.e.r) {
				return [];
			}
			decodedRange.s.r = range;
			break;
		default:
			decodedRange = range;
	}
	const clampedRange = clampLargeExportRange(
		sheet,
		decodedRange,
		budget,
		options.range == null || typeof options.range === "number",
	);
	if (!clampedRange) {
		return [];
	}
	decodedRange = clampedRange;
	// When headers are explicitly provided, data starts at the first row (no offset)
	if (header > 0) {
		offset = 0;
	}

	const out: any[] = [];
	let outputIndex = 0;
	let rowIdx = decodedRange.s.r;
	const headerBudget = new WorksheetCellBudget(options.maxOutputChars, DEFAULT_MAX_TEXT_CHARS, "maxOutputChars");
	const header_cnt: Record<string, number> = Object.create(null);
	const colinfo: any[] = (options.skipHidden && sheet["!cols"]) || [];
	const rowinfo: any[] = (options.skipHidden && sheet["!rows"]) || [];

	// Build header labels from the first row (or from explicit options)
	for (let colIdx = decodedRange.s.c; colIdx <= decodedRange.e.c; ++colIdx) {
		if ((colinfo[colIdx] || {}).hidden) {
			continue;
		}
		const val = getCell(sheet, rowIdx, colIdx);
		let cellValue: any, headerLabel: any;
		switch (header) {
			case 1: // Raw array: use zero-based column offset as index
				headers[colIdx] = colIdx - decodedRange.s.c;
				break;
			case 2: // Column-letter keys
				headers[colIdx] = encodeCol(colIdx);
				break;
			case 3: // Caller-supplied headers
				headers[colIdx] = (options.header as string[])[colIdx - decodedRange.s.c];
				headerBudget.charge("JSON header character", headers[colIdx]?.length ?? 0);
				break;
			default: {
				// Derive key from the header row cell value; use "__EMPTY" for blank headers
				const _val = val == null ? { w: "__EMPTY", t: "s" } : val;
				headerLabel = cellValue = formatCell(_val as CellObject, null, options);
				headerBudget.check("JSON header character", cellValue.length);
				// Deduplicate by appending "_1", "_2", ... for repeated header labels
				let counter = header_cnt[cellValue] || 0;
				if (!counter) {
					headerBudget.charge("JSON header character", cellValue.length);
					header_cnt[cellValue] = 1;
				} else {
					do {
						headerBudget.charge("JSON header character", cellValue.length + 1 + String(counter).length);
						headerLabel = cellValue + "_" + counter++;
					} while (header_cnt[headerLabel]);
					header_cnt[cellValue] = counter;
					header_cnt[headerLabel] = 1;
				}
				headers[colIdx] = headerLabel;
			}
		}
	}

	const dense = sheet["!data"] != null;
	const colNames: string[] | null = dense ? null : [];
	if (colNames) {
		for (let colIdx = decodedRange.s.c; colIdx <= decodedRange.e.c; ++colIdx) {
			colNames[colIdx] = encodeCol(colIdx);
		}
	}

	const raw = options.raw || !Object.hasOwn(options, "raw");
	const isoDateOutput = options.dateOutput === "iso";
	const convertToLocal = !options.UTC && options.raw !== false && !isoDateOutput;

	// Build data rows starting after the header row (unless offset is 0)
	for (rowIdx = decodedRange.s.r + offset; rowIdx <= decodedRange.e.r; ++rowIdx) {
		if ((rowinfo[rowIdx] || {}).hidden) {
			continue;
		}
		const row = buildJsonRow(
			sheet,
			decodedRange,
			rowIdx,
			header,
			headers,
			colNames,
			options,
			raw,
			isoDateOutput,
			convertToLocal,
		);
		if (!row.isempty || (header === 1 ? options.blankrows !== false : !!options.blankrows)) {
			out[outputIndex++] = row.row;
		}
	}
	out.length = outputIndex;
	return out;
}

/**
 * Add an array of JSON objects to an existing worksheet, or create a new one.
 *
 * Object keys become column headers (written in the first row unless
 * `skipHeader` is set). Supports dense and sparse storage, origin offsets,
 * date handling, and automatic type detection.
 *
 * @param existingSheet - An existing worksheet to append to, or `null` to create a new one
 * @param jsonData - Array of plain objects whose keys map to column headers
 * @param opts - Optional settings (header, origin, dense, skipHeader, cellDates, UTC, dateNF, nullError)
 * @returns The updated or newly created worksheet
 */
export function addJsonToSheet(existingSheet: WorkSheet | null, jsonData: any[], opts?: JSON2SheetOpts): WorkSheet {
	const options: any = opts || {};
	const dense = existingSheet ? (existingSheet as any)["!data"] != null : !!options.dense;
	// offset is 1 to reserve the first row for headers, 0 when skipHeader is set
	const offset = +!options.skipHeader;
	const worksheet: any = existingSheet || {};
	if (!existingSheet && dense) {
		worksheet["!data"] = [];
	}

	let originRow = 0,
		originCol = 0;
	if (worksheet && options.origin != null) {
		if (typeof options.origin === "number") {
			originRow = options.origin;
		} else {
			const parsedOrigin = typeof options.origin === "string" ? decodeCell(options.origin) : options.origin;
			originRow = parsedOrigin.r;
			originCol = parsedOrigin.c;
		}
	}

	const range: Range = { s: { c: 0, r: 0 }, e: { c: originCol, r: originRow + jsonData.length - 1 + offset } };
	if (worksheet["!ref"]) {
		const existingRange = safeDecodeRange(worksheet["!ref"]);
		range.e.c = Math.max(range.e.c, existingRange.e.c);
		range.e.r = Math.max(range.e.r, existingRange.e.r);
		// origin of -1 means "append after the last row"
		if (originRow === -1) {
			originRow = existingRange.e.r + 1;
			range.e.r = originRow + jsonData.length - 1 + offset;
		}
	} else {
		if (originRow === -1) {
			originRow = 0;
			range.e.r = jsonData.length - 1 + offset;
		}
	}

	// Validate the full input before adding cells or changing a caller-provided header.
	if (
		!Number.isSafeInteger(originRow) ||
		originRow < 0 ||
		originRow >= XLSX_MAX_ROWS ||
		!Number.isSafeInteger(originCol) ||
		originCol < 0 ||
		originCol >= XLSX_MAX_COLUMNS ||
		originRow + jsonData.length + offset > XLSX_MAX_ROWS
	) {
		throw new XlsxError("INVALID_ARGUMENT", "JSON input exceeds XLSX worksheet bounds");
	}
	const headers: string[] = options.header || [];
	const nextHeaders = headers.slice();
	const indexes = new Map<string, number>();
	const maxColumns = XLSX_MAX_COLUMNS - originCol;
	if (nextHeaders.length > maxColumns) {
		throw new XlsxError("LIMIT_EXCEEDED", "JSON input exceeds XLSX column limit");
	}
	for (let i = 0; i < nextHeaders.length; ++i) {
		const key = nextHeaders[i];
		if (!indexes.has(key)) {
			indexes.set(key, i);
		}
	}
	const budget = new WorksheetCellBudget(options.maxWorksheetCells, DEFAULT_MAX_IMPORT_CELLS);
	// Empty objects still consume a row in dense mode.
	budget.charge("worksheet JSON row", jsonData.length);
	const rowKeys: string[][] = [];
	for (let r = 0; r < jsonData.length; ++r) {
		const keys = Object.keys(jsonData[r]);
		budget.charge("worksheet cell", keys.length);
		for (let ki = 0; ki < keys.length; ++ki) {
			const key = keys[ki];
			if (indexes.has(key)) {
				continue;
			}
			if (nextHeaders.length >= maxColumns) {
				throw new XlsxError("LIMIT_EXCEEDED", "JSON input exceeds XLSX column limit");
			}
			indexes.set(key, nextHeaders.length);
			nextHeaders.push(key);
		}
		rowKeys[r] = keys;
	}
	if (offset) {
		budget.charge("worksheet header cell", nextHeaders.length);
	}
	for (let i = headers.length; i < nextHeaders.length; i++) {
		headers.push(nextHeaders[i]);
	}

	const colNames: string[] = [];
	const getColName = (col: number): string => {
		let name = colNames[col];
		if (name === undefined) {
			name = encodeCol(col);
			colNames[col] = name;
		}
		return name;
	};
	const isFreshSheet = existingSheet == null;
	const defaultDateFmt = options.dateNF || formatTable[14];
	const useUtc = !!options.UTC;
	const useCellDates = !!options.cellDates;
	const useNullError = !!options.nullError;

	for (let rowIdx = 0; rowIdx < jsonData.length; ++rowIdx) {
		const rowObj = jsonData[rowIdx];
		const targetRow = originRow + rowIdx + offset;
		let denseRow: any = null;
		if (dense) {
			denseRow = worksheet["!data"][targetRow];
			if (!denseRow) {
				denseRow = [];
				worksheet["!data"][targetRow] = denseRow;
			}
		}
		const rowStr = dense ? "" : String(targetRow + 1);
		const keys = rowKeys[rowIdx];
		for (let ki = 0; ki < keys.length; ++ki) {
			const key = keys[ki];
			const colIdx = indexes.get(key)!;
			let value = rowObj[key];
			let cellType = "z";
			let dateFormat = "";
			const targetCol = originCol + colIdx;
			const ref = dense ? "" : getColName(targetCol) + rowStr;
			const cell: any = isFreshSheet ? undefined : dense ? denseRow[targetCol] : worksheet[ref];

			// If the value is a pre-built cell object (non-Date object), store it directly
			if (value && typeof value === "object" && !(value instanceof Date)) {
				if (dense) {
					denseRow[targetCol] = value;
				} else {
					worksheet[ref] = value;
				}
			} else {
				if (typeof value === "number") {
					cellType = "n";
				} else if (typeof value === "boolean") {
					cellType = "b";
				} else if (typeof value === "string") {
					cellType = "s";
				} else if (value instanceof Date) {
					cellType = "d";
					if (!useUtc) {
						value = localToUtc(value);
					}
					if (!useCellDates) {
						cellType = "n";
						value = dateToSerialNumber(value);
					}
					// Preserve an existing date format on the cell if valid, else use option or default
					dateFormat =
						cell != null && cell.z && isDateFormat(String(cell.z)) ? String(cell.z) : defaultDateFmt;
				} else if (value === null && useNullError) {
					cellType = "e";
					value = 0;
				}

				if (!cell) {
					// Create a new cell object
					const newCell: any = { t: cellType, v: value };
					if (dateFormat) {
						newCell.z = dateFormat;
					}
					if (dense) {
						denseRow[targetCol] = newCell;
					} else {
						worksheet[ref] = newCell;
					}
				} else {
					// Update the existing cell in place
					cell.t = cellType;
					cell.v = value;
					delete cell.w; // invalidate cached formatted string
					if (dateFormat) {
						cell.z = dateFormat;
					}
				}
			}
		}
	}

	range.e.c = Math.max(range.e.c, originCol + headers.length - 1);
	const encodedOriginRow = encodeRow(originRow);
	if (dense && !worksheet["!data"][originRow]) {
		worksheet["!data"][originRow] = [];
	}
	// Write header row unless skipHeader was set (offset === 0)
	if (offset) {
		for (let colIdx = 0; colIdx < headers.length; ++colIdx) {
			if (dense) {
				worksheet["!data"][originRow][colIdx + originCol] = { t: "s", v: headers[colIdx] };
			} else {
				worksheet[encodeCol(colIdx + originCol) + encodedOriginRow] = { t: "s", v: headers[colIdx] };
			}
		}
	}
	worksheet["!ref"] = encodeRange(range);
	return worksheet as WorkSheet;
}

/**
 * Create a new worksheet from an array of JSON objects.
 *
 * This is a convenience wrapper around `addJsonToSheet` that always creates
 * a fresh worksheet.
 *
 * @param js - Array of plain objects whose keys map to column headers
 * @param opts - Optional settings (same as `addJsonToSheet`)
 * @returns A new worksheet populated with the given data
 */
export function jsonToSheet(js: any[], opts?: JSON2SheetOpts): WorkSheet {
	return addJsonToSheet(null, js, opts);
}
