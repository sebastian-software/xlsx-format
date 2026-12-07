import type { CellObject } from "../types.js";
import { BErr } from "../types.js";
import { formatNumber, getDateTimeFormatKind, type DateTimeFormatKind } from "../ssf/format.js";
import { DEFAULT_FORMAT_MAP, DEFAULT_FORMAT_STRINGS, formatTable } from "../ssf/table.js";
import { dateToSerialNumber, serialNumberToDate, localToUtc } from "../utils/date.js";

function resolveNumberFormat(fmt: unknown, options?: any): string | undefined {
	if (typeof fmt === "string") {
		return fmt === "m/d/yy" && options?.dateNF ? String(options.dateNF) : fmt;
	}
	if (typeof fmt !== "number") {
		return undefined;
	}
	if (fmt === 14 && options?.dateNF) {
		return String(options.dateNF);
	}
	const table = options?.table || formatTable;
	return table[fmt] || table[DEFAULT_FORMAT_MAP[fmt]] || DEFAULT_FORMAT_STRINGS[fmt];
}

function resolveCellNumberFormat(cell: CellObject, options?: any): string | undefined {
	return resolveNumberFormat(cell.z ?? cell.XF?.numFmt ?? cell.XF?.numFmtId, options);
}

/** Return the date/time classification for a cell's number format. */
export function getCellDateTimeFormatKind(cell: CellObject, options?: any): DateTimeFormatKind {
	const fmt = resolveCellNumberFormat(cell, options);
	return fmt ? getDateTimeFormatKind(fmt) : "none";
}

function pad2(value: number): string {
	return value < 10 ? "0" + value : "" + value;
}

function formatDateIso(date: Date, kind: DateTimeFormatKind): string {
	const year = date.getUTCFullYear();
	const month = date.getUTCMonth() + 1;
	const day = date.getUTCDate();
	const hours = date.getUTCHours();
	const minutes = date.getUTCMinutes();
	const seconds = date.getUTCSeconds();
	const yearPart = year < 1000 ? String(year).padStart(4, "0") : String(year);
	const datePart = `${yearPart}-${pad2(month)}-${pad2(day)}`;
	if (kind === "date") {
		return datePart;
	}
	return `${datePart}T${pad2(hours)}:${pad2(minutes)}:${pad2(seconds)}`;
}

function inferDateKind(date: Date, options?: any): DateTimeFormatKind {
	const useUtc = options?.UTC !== false;
	const hours = useUtc ? date.getUTCHours() : date.getHours();
	const minutes = useUtc ? date.getUTCMinutes() : date.getMinutes();
	const seconds = useUtc ? date.getUTCSeconds() : date.getSeconds();
	const ms = useUtc ? date.getUTCMilliseconds() : date.getMilliseconds();
	return hours || minutes || seconds || ms ? "datetime" : "date";
}

function normalizeDateOutput(date: Date, options?: any): Date {
	return options?.UTC === false ? localToUtc(date) : date;
}

/**
 * Attempt to format a cell value using the cell's number format or XF record.
 * Falls back to a plain string coercion if all formatting attempts fail.
 */
function safeFormatCell(cell: CellObject, value: any, options: any, cache: boolean): string {
	const isDateCell = cell.t === "d" && value instanceof Date;
	const dateFormat = cell.t === "d" && !cell.z ? options?.dateNF : undefined;
	if (dateFormat && cache) {
		cell.z = dateFormat;
	}
	const numberFormat = dateFormat ? resolveNumberFormat(dateFormat, options) : resolveCellNumberFormat(cell, options);
	const format = (fmt: string | number): string => {
		const text = formatNumber(fmt, isDateCell ? dateToSerialNumber(value, options?.date1904) : value, options);
		if (cache) {
			cell.w = text;
		}
		return text;
	};
	if (numberFormat != null) {
		try {
			return format(numberFormat);
		} catch {}
	}
	// Fall back to the XF format ID, the default short date or General.
	try {
		return format(cell.XF?.numFmtId || (isDateCell ? 14 : 0));
	} catch {
		return "" + value;
	}
}

/**
 * Format a cell's value into its display string representation.
 *
 * Returns the cached `cell.w` if already computed, otherwise formats the value
 * using the cell's number format string or XF style information.
 *
 * @param cell - The cell object to format
 * @param value - Optional override value; if omitted, uses `cell.v`
 * @param options - Optional settings (e.g. `dateNF` for a default date format)
 * @returns The formatted display string, or empty string for null/blank cells
 */
export function formatCell(cell: CellObject, value?: any, options?: any): string {
	// Null cells or cells with type "z" (stub/blank) produce empty strings
	if (cell == null || cell.t == null || cell.t === "z") {
		return "";
	}
	const useCache = value == null;
	if (useCache && cell.w !== undefined) {
		return cell.w;
	}
	const cellValue = value ?? cell.v;
	if (cell.t === "e") {
		return BErr[cellValue as number] || String(cellValue);
	}
	return safeFormatCell(cell, cellValue, options, useCache);
}

/**
 * Format a cell for worksheet export APIs.
 *
 * This mirrors `formatCell` by default. With `dateOutput: "iso"`, date and
 * datetime number formats are rendered as stable ISO-like strings, while
 * time-only formats keep their display value instead of becoming epoch dates.
 */
export function formatCellForOutput(cell: CellObject, value?: any, options?: any): string {
	if (options?.dateOutput !== "iso") {
		return formatCell(cell, value, options);
	}
	const cellValue = value == null ? cell.v : value;
	const kind = getCellDateTimeFormatKind(cell, options);
	if (cell.t === "n" && typeof cellValue === "number") {
		if (kind === "date" || kind === "datetime") {
			return formatDateIso(normalizeDateOutput(serialNumberToDate(cellValue, options?.date1904), options), kind);
		}
		return formatCell(cell, value, options);
	}
	if (cellValue instanceof Date) {
		return formatDateIso(
			normalizeDateOutput(cellValue, options),
			kind === "none" || kind === "time" ? inferDateKind(cellValue, options) : kind,
		);
	}
	return formatCell(cell, value, options);
}
