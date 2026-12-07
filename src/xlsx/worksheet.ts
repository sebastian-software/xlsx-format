import { firstElement, scanTags } from "../xml/scan.js";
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
import {
	assertXmlCountWithinLimit,
	assertXmlPartLimits,
	DEFAULT_MAX_WORKSHEET_ROWS,
	DEFAULT_MAX_XML_ATTRIBUTES_PER_TAG,
	xmlOptionLimit,
} from "../xml/limits.js";
import { safeDecodeRange, encodeRange, encodeCell, encodeCol, worksheetCells } from "../utils/cell.js";
import { formatNumber, getDateTimeFormatKind } from "../ssf/format.js";
import { workbookNumberFormat } from "../ssf/table.js";
import { dateToSerialNumber, serialNumberToDate } from "../utils/date.js";
import { safeRichTextXml, parseStringItem, type SST, type XLString } from "./shared-strings.js";
import type { StylesData } from "./styles.js";
import { getStyleFromXf } from "./styles.js";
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

function parseWorksheetCellColumn(ref: string, expectedRow: number): number {
	const len = ref.length;
	let i = 0;
	let column = 0;
	while (i < len) {
		const code = ref.charCodeAt(i);
		if (code >= 65 && code <= 90) {
			column = 26 * column + (code - 64);
			++i;
		} else {
			break;
		}
	}
	if (i === 0 || i === len) {
		throw new XlsxError("MALFORMED", "Invalid worksheet cell reference");
	}
	const firstDigit = ref.charCodeAt(i);
	if (firstDigit < 49 || firstDigit > 57) {
		throw new XlsxError("MALFORMED", "Invalid worksheet cell reference");
	}
	let row = firstDigit - 48;
	++i;
	while (i < len) {
		const code = ref.charCodeAt(i);
		if (code < 48 || code > 57) {
			throw new XlsxError("MALFORMED", "Invalid worksheet cell reference");
		}
		row = 10 * row + (code - 48);
		++i;
	}
	row -= 1;
	if (!Number.isSafeInteger(row) || row < 0 || row >= XLSX_MAX_ROWS) {
		throw new XlsxError("MALFORMED", "Invalid worksheet cell row: value exceeds XLSX worksheet bounds");
	}
	if (row !== expectedRow) {
		throw new XlsxError("MALFORMED", "Invalid worksheet cell reference: row does not match containing row");
	}
	column -= 1;
	if (!Number.isSafeInteger(column) || column < 0 || column >= XLSX_MAX_COLUMNS) {
		throw new XlsxError("MALFORMED", "Invalid worksheet cell column: value exceeds XLSX worksheet bounds");
	}
	return column;
}

/** Check whether the XML tag name in `str[nameStart..nameEnd)` has the given local name (stripping optional `ns:`). */
function matchLocalTagName(str: string, nameStart: number, nameEnd: number, expected: string): number {
	let colonPos = -1;
	for (let i = nameStart; i < nameEnd; ++i) {
		if (str.charCodeAt(i) === 58) {
			colonPos = i;
			break;
		}
	}
	const localStart = colonPos === -1 ? nameStart : colonPos + 1;
	const expectedLen = expected.length;
	if (nameEnd - localStart !== expectedLen) {
		return -1;
	}
	for (let j = 0; j < expectedLen; ++j) {
		if (str.charCodeAt(localStart + j) !== expected.charCodeAt(j)) {
			return -1;
		}
	}
	return colonPos === -1 ? 0 : colonPos - nameStart;
}

let lastCloseTagEnd = 0;

/**
 * Find the closing tag `</[ns:]localName>` starting at `from` and before `limit`.
 * Returns the start index (or -1 if not found) and stores the end index in `lastCloseTagEnd`,
 * avoiding object allocation and string concatenation on the common unprefixed path.
 */
function findClosingTagStart(
	str: string,
	from: number,
	limit: number,
	localName: string,
	closeNeedle: string,
	hasPrefix: boolean,
): number {
	if (!hasPrefix) {
		const idx = str.indexOf(closeNeedle, from);
		if (idx !== -1 && idx + closeNeedle.length <= limit) {
			lastCloseTagEnd = idx + closeNeedle.length;
			return idx;
		}
	}
	let pos = from;
	while (pos < limit) {
		const idx = str.indexOf("</", pos);
		if (idx === -1 || idx >= limit) {
			return -1;
		}
		const gt = str.indexOf(">", idx + 2);
		if (gt === -1 || gt >= limit) {
			return -1;
		}
		let nameEnd = gt;
		while (nameEnd > idx + 2 && str.charCodeAt(nameEnd - 1) <= 32) {
			--nameEnd;
		}
		if (matchLocalTagName(str, idx + 2, nameEnd, localName) !== -1) {
			lastCloseTagEnd = gt + 1;
			return idx;
		}
		pos = gt + 1;
	}
	return -1;
}

/** Skip `<!-- ... -->` or `<![CDATA[ ... ]]>` starting at `ltPos`. Returns index after construct, or -1 if neither. */
function skipXmlSpecial(str: string, ltPos: number, limit: number): number {
	if (ltPos + 3 < limit && str.charCodeAt(ltPos + 2) === 45 && str.charCodeAt(ltPos + 3) === 45) {
		const end = str.indexOf("-->", ltPos + 4);
		return end === -1 || end + 3 > limit ? limit : end + 3;
	}
	if (str.startsWith("<![CDATA[", ltPos)) {
		const end = str.indexOf("]]>", ltPos + 9);
		return end === -1 || end + 3 > limit ? limit : end + 3;
	}
	return -1;
}

/**
 * Scan XML tag attributes from `str[attrStart..attrEnd)` without regex or object allocation,
 * invoking `onAttr(localNameLower, value)` for each attribute and enforcing `maxAttrs`.
 */
function scanTagAttributes(
	str: string,
	attrStart: number,
	attrEnd: number,
	maxAttrs: number,
	onAttr: (nameStart: number, nameEnd: number, valStart: number, valEnd: number, isExt: boolean) => void,
): void {
	let i = attrStart;
	let attrCount = 0;
	while (i < attrEnd) {
		while (i < attrEnd && str.charCodeAt(i) <= 32) {
			++i;
		}
		if (i >= attrEnd || str.charCodeAt(i) === 47) {
			break;
		}
		const rawNameStart = i;
		let colonPos = -1;
		while (i < attrEnd) {
			const c = str.charCodeAt(i);
			if (c === 61 || c <= 32 || c === 47 || c === 62) {
				break;
			}
			if (c === 58 && colonPos === -1) {
				colonPos = i;
			}
			++i;
		}
		const rawNameEnd = i;
		while (i < attrEnd && str.charCodeAt(i) <= 32) {
			++i;
		}
		if (i >= attrEnd || str.charCodeAt(i) !== 61) {
			continue;
		}
		++i; // skip '='
		while (i < attrEnd && str.charCodeAt(i) <= 32) {
			++i;
		}
		if (i >= attrEnd) {
			break;
		}
		const q = str.charCodeAt(i);
		let valStart: number;
		let valEnd: number;
		if (q === 34 || q === 39) {
			valStart = i + 1;
			const closeQ = str.indexOf(q === 34 ? '"' : "'", valStart);
			if (closeQ === -1 || closeQ > attrEnd) {
				break;
			}
			valEnd = closeQ;
			i = closeQ + 1;
		} else {
			valStart = i;
			while (i < attrEnd) {
				const c = str.charCodeAt(i);
				if (c <= 32 || c === 47 || c === 62) {
					break;
				}
				++i;
			}
			valEnd = i;
		}

		if (++attrCount > maxAttrs) {
			throw new XlsxError(
				"LIMIT_EXCEEDED",
				`Invalid XML: XML attribute count ${attrCount} exceeds limit ${maxAttrs}`,
			);
		}

		let localStart = rawNameStart;
		let localEnd = rawNameEnd;
		let isExt = false;
		if (colonPos === -1) {
			// Match parseXmlTag behavior: truncate non-prefixed attribute at first '_' if index > 0
			for (let k = rawNameStart + 1; k < rawNameEnd; ++k) {
				if (str.charCodeAt(k) === 95) {
					localEnd = k;
					break;
				}
			}
		} else {
			localStart = colonPos + 1;
			isExt =
				colonPos - rawNameStart >= 3 &&
				str.charCodeAt(colonPos - 3) === 101 &&
				str.charCodeAt(colonPos - 2) === 120 &&
				str.charCodeAt(colonPos - 1) === 116;
		}
		onAttr(localStart, localEnd, valStart, valEnd, isExt);
	}
}

/** Match an ASCII attribute name case-insensitively without slicing. */
function eqAttrLower(str: string, start: number, end: number, lower: string): boolean {
	const len = lower.length;
	if (end - start !== len) {
		return false;
	}
	for (let i = 0; i < len; ++i) {
		if ((str.charCodeAt(start + i) | 32) !== lower.charCodeAt(i)) {
			return false;
		}
	}
	return true;
}

interface CachedReadStyle {
	numFmtId: number;
	numberFormat: string | undefined;
	fmtKind: "none" | "date" | "time" | "datetime";
	styleTemplate: ReturnType<typeof getStyleFromXf>;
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
	strs?: SST,
): void {
	const dense = s["!data"] != null;
	const denseData = s["!data"];
	const date1904 = wb?.WBProps?.date1904;
	const cellFormula = opts.cellFormula !== false;
	const cellText = opts.cellText !== false;
	const cellDates = !!opts.cellDates;
	const cellStyles = !!opts.cellStyles;
	const cellNF = !!opts.cellNF;
	const cellHTML = opts.cellHTML !== false;
	const sheetStubs = !!opts.sheetStubs;
	const sheetRowsLimit = opts.sheetRows || 0;
	const formatOpts = { date1904, dateNF: opts.dateNF };
	const maxXmlAttributesPerTag = xmlOptionLimit(
		opts?.maxXmlAttributesPerTag,
		DEFAULT_MAX_XML_ATTRIBUTES_PER_TAG,
		"maxXmlAttributesPerTag",
	);

	// Cache per-styleIndex lookups so we don't recompute getStyleFromXf / getDateTimeFormatKind per cell
	const styleCache: (CachedReadStyle | null | undefined)[] = [];
	const getCachedStyle = (cellStyle: number): CachedReadStyle | null => {
		let entry = styleCache[cellStyle];
		if (entry !== undefined) {
			return entry;
		}
		const xf = styles?.CellXf[cellStyle];
		if (!xf) {
			styleCache[cellStyle] = null;
			return null;
		}
		const numberFormat = workbookNumberFormat(xf.numFmtId, styles.NumberFmt);
		entry = {
			numFmtId: xf.numFmtId,
			numberFormat,
			fmtKind: typeof numberFormat === "string" ? getDateTimeFormatKind(numberFormat) : "none",
			styleTemplate: cellStyles ? getStyleFromXf(styles, cellStyle) : undefined,
		};
		styleCache[cellStyle] = entry;
		return entry;
	};

	let rowCount = 0;
	const sharedFormulas = new Map<string, { formula: string; origin: string; originAddr: { r: number; c: number } }>();
	const pendingSharedFormulas: { cell: CellObject; ref: string; targetR: number; targetC: number; si: string }[] = [];
	const unresolvedSharedFormulaIds = new Set<string>();
	const expandFormula = (
		master: { formula: string; originAddr: { r: number; c: number } },
		targetR: number,
		targetC: number,
	): string => {
		const textBudget: WorksheetCellBudget = opts.textBudget;
		textBudget.charge("expanded formula character", master.formula.length);
		const formula = shiftFormulaStr(master.formula, {
			r: targetR - master.originAddr.r,
			c: targetC - master.originAddr.c,
		});
		textBudget.charge("expanded formula character", Math.max(0, formula.length - master.formula.length));
		return formula;
	};

	const dataLen = sdata.length;
	let pos = 0;

	while (pos < dataLen) {
		const rowOpen = sdata.indexOf("<", pos);
		if (rowOpen === -1) {
			break;
		}
		const nextChar = sdata.charCodeAt(rowOpen + 1);
		if (nextChar === 33) {
			const skipped = skipXmlSpecial(sdata, rowOpen, dataLen);
			pos = skipped !== -1 ? skipped : rowOpen + 1;
			continue;
		}
		if (nextChar === 47 || nextChar === 63) {
			const gt = sdata.indexOf(">", rowOpen + 2);
			if (gt === -1) {
				break;
			}
			pos = gt + 1;
			continue;
		}
		const rowTagEnd = sdata.indexOf(">", rowOpen + 1);
		if (rowTagEnd === -1) {
			break;
		}
		let rowNameEnd = rowOpen + 1;
		while (rowNameEnd < rowTagEnd) {
			const c = sdata.charCodeAt(rowNameEnd);
			if (c <= 32 || c === 47) {
				break;
			}
			++rowNameEnd;
		}
		const rowPrefixLen = matchLocalTagName(sdata, rowOpen + 1, rowNameEnd, "row");
		if (rowPrefixLen === -1) {
			pos = rowTagEnd + 1;
			continue;
		}

		assertXmlCountWithinLimit("worksheet row", ++rowCount, maxWorksheetRows);

		let rowR: string | undefined;
		let rowHt: string | undefined;
		let rowHidden: string | undefined;
		const rowSelfClosing = sdata.charCodeAt(rowTagEnd - 1) === 47;
		const rowAttrEnd = rowSelfClosing ? rowTagEnd - 1 : rowTagEnd;
		if (rowNameEnd < rowAttrEnd) {
			scanTagAttributes(sdata, rowNameEnd, rowAttrEnd, maxXmlAttributesPerTag, (ns, ne, vs, ve, isExt) => {
				const nLen = ne - ns;
				if (nLen === 1 && (sdata.charCodeAt(ns) | 32) === 114) {
					if (!isExt || rowR === undefined) {
						rowR = sdata.slice(vs, ve);
					}
				} else if (nLen === 2 && eqAttrLower(sdata, ns, ne, "ht")) {
					if (!isExt || rowHt === undefined) {
						rowHt = sdata.slice(vs, ve);
					}
				} else if (nLen === 6 && eqAttrLower(sdata, ns, ne, "hidden")) {
					if (!isExt || rowHidden === undefined) {
						rowHidden = sdata.slice(vs, ve);
					}
				}
			});
		}
		// Row numbers in XML are 1-based
		const R = parseInt(rowR as any, 10) - 1;
		if (!Number.isSafeInteger(R) || R < 0 || R >= XLSX_MAX_ROWS) {
			throw new XlsxError("MALFORMED", "Invalid worksheet row index: value exceeds XLSX worksheet bounds");
		}

		const rowIsWithinLimit = !sheetRowsLimit || R < sheetRowsLimit;
		// Extract row properties (height, hidden) only for retained rows.
		if (rowIsWithinLimit && (rowHt !== undefined || rowHidden !== undefined)) {
			if (!s["!rows"]) {
				s["!rows"] = [];
			}
			if (!s["!rows"][R]) {
				s["!rows"][R] = {};
			}
			if (rowHt !== undefined) {
				const hpt = parseFloat(rowHt);
				if (Number.isFinite(hpt)) {
					s["!rows"][R].hpt = hpt;
				}
			}
			if (rowHidden === "1") {
				s["!rows"][R].hidden = true;
			}
		}

		let rowBodyStart: number;
		let rowBodyEnd: number;
		if (rowSelfClosing) {
			rowBodyStart = rowTagEnd + 1;
			rowBodyEnd = rowTagEnd + 1;
			pos = rowTagEnd + 1;
		} else {
			rowBodyStart = rowTagEnd + 1;
			const rowCloseStart = findClosingTagStart(sdata, rowBodyStart, dataLen, "row", "</row>", rowPrefixLen > 0);
			if (rowCloseStart !== -1) {
				rowBodyEnd = rowCloseStart;
				pos = lastCloseTagEnd;
			} else {
				rowBodyEnd = dataLen;
				pos = dataLen;
			}
		}

		// Skipped rows are not materialized. If a retained cell references a
		// shared-formula master later in the sheet, scan only until those masters
		// are found and count every inspected cell against the safety limit.
		if (!rowIsWithinLimit) {
			if (cellFormula && unresolvedSharedFormulaIds.size > 0 && rowBodyStart < rowBodyEnd) {
				let cPos = rowBodyStart;
				while (cPos < rowBodyEnd) {
					const cOpen = sdata.indexOf("<", cPos);
					if (cOpen === -1 || cOpen >= rowBodyEnd) {
						break;
					}
					const cNext = sdata.charCodeAt(cOpen + 1);
					if (cNext === 33) {
						const skipped = skipXmlSpecial(sdata, cOpen, rowBodyEnd);
						cPos = skipped !== -1 ? skipped : cOpen + 1;
						continue;
					}
					const cTagEnd = sdata.indexOf(">", cOpen + 1);
					if (cTagEnd === -1 || cTagEnd >= rowBodyEnd) {
						break;
					}
					if (cNext === 47 || cNext === 63) {
						cPos = cTagEnd + 1;
						continue;
					}
					let cNameEnd = cOpen + 1;
					while (cNameEnd < cTagEnd) {
						const ch = sdata.charCodeAt(cNameEnd);
						if (ch <= 32 || ch === 47) {
							break;
						}
						++cNameEnd;
					}
					const cPrefixLen = matchLocalTagName(sdata, cOpen + 1, cNameEnd, "c");
					if (cPrefixLen === -1) {
						cPos = cTagEnd + 1;
						continue;
					}
					budget.charge("worksheet cell", 1);
					const cSelfClosing = sdata.charCodeAt(cTagEnd - 1) === 47;
					let cBodyEnd: number;
					if (cSelfClosing) {
						cBodyEnd = cTagEnd + 1;
						cPos = cTagEnd + 1;
					} else {
						const cCloseStart = findClosingTagStart(
							sdata,
							cTagEnd + 1,
							rowBodyEnd,
							"c",
							"</c>",
							cPrefixLen > 0,
						);
						if (cCloseStart !== -1) {
							cBodyEnd = cCloseStart;
							cPos = lastCloseTagEnd;
						} else {
							cBodyEnd = rowBodyEnd;
							cPos = rowBodyEnd;
						}
					}
					let skippedRef: string | undefined;
					scanTagAttributes(
						sdata,
						cNameEnd,
						cSelfClosing ? cTagEnd - 1 : cTagEnd,
						maxXmlAttributesPerTag,
						(ns, ne, vs, ve, isExt) => {
							if (
								ne - ns === 1 &&
								(sdata.charCodeAt(ns) | 32) === 114 &&
								(!isExt || skippedRef === undefined)
							) {
								skippedRef = sdata.slice(vs, ve);
							}
						},
					);
					if (!skippedRef || cSelfClosing) {
						continue;
					}
					// Look for <f ...>...</f> inside skipped cell
					let innerPos = cTagEnd + 1;
					while (innerPos < cBodyEnd) {
						const tOpen = sdata.indexOf("<", innerPos);
						if (tOpen === -1 || tOpen >= cBodyEnd) {
							break;
						}
						const tEnd = sdata.indexOf(">", tOpen + 1);
						if (tEnd === -1 || tEnd >= cBodyEnd) {
							break;
						}
						let tNameEnd = tOpen + 1;
						while (tNameEnd < tEnd) {
							const ch = sdata.charCodeAt(tNameEnd);
							if (ch <= 32 || ch === 47) {
								break;
							}
							++tNameEnd;
						}
						const fPrefixLen = matchLocalTagName(sdata, tOpen + 1, tNameEnd, "f");
						if (fPrefixLen === -1) {
							innerPos = tEnd + 1;
							continue;
						}
						const fSelfClosing = sdata.charCodeAt(tEnd - 1) === 47;
						if (fSelfClosing) {
							innerPos = tEnd + 1;
							continue;
						}
						const fCloseStart = findClosingTagStart(sdata, tEnd + 1, cBodyEnd, "f", "</f>", fPrefixLen > 0);
						if (fCloseStart === -1 || fCloseStart === tEnd + 1) {
							innerPos = fCloseStart !== -1 ? lastCloseTagEnd : cBodyEnd;
							continue;
						}
						const skippedCol = parseWorksheetCellColumn(skippedRef, R);
						if (fCloseStart - (tEnd + 1) > 8192 * 8) {
							throw new XlsxError(
								"LIMIT_EXCEEDED",
								"Worksheet formula exceeds the 8,192-character limit",
							);
						}
						let fType: string | undefined;
						let fSi: string | undefined;
						scanTagAttributes(sdata, tNameEnd, tEnd, maxXmlAttributesPerTag, (ns, ne, vs, ve, isExt) => {
							const nLen = ne - ns;
							if (nLen === 1 && (sdata.charCodeAt(ns) | 32) === 116 && (!isExt || fType === undefined)) {
								fType = sdata.slice(vs, ve);
							} else if (
								nLen === 2 &&
								eqAttrLower(sdata, ns, ne, "si") &&
								(!isExt || fSi === undefined)
							) {
								fSi = sdata.slice(vs, ve);
							}
						});
						if (fType === "shared" && fSi != null && unresolvedSharedFormulaIds.has(fSi)) {
							const formula = unescapeXml(sdata.slice(tEnd + 1, fCloseStart));
							if (formula.length > 8192) {
								throw new XlsxError(
									"LIMIT_EXCEEDED",
									"Worksheet formula exceeds the 8,192-character limit",
								);
							}
							sharedFormulas.set(fSi, {
								formula,
								origin: skippedRef,
								originAddr: { r: R, c: skippedCol },
							});
							unresolvedSharedFormulaIds.delete(fSi);
						}
						break;
					}
					if (unresolvedSharedFormulaIds.size === 0) {
						break;
					}
				}
			}
			continue;
		}

		// Parse cells in this row
		let denseRow = dense ? denseData![R] : undefined;
		let cPos = rowBodyStart;
		while (cPos < rowBodyEnd) {
			const cOpen = sdata.indexOf("<", cPos);
			if (cOpen === -1 || cOpen >= rowBodyEnd) {
				break;
			}
			const cNext = sdata.charCodeAt(cOpen + 1);
			if (cNext === 33) {
				const skipped = skipXmlSpecial(sdata, cOpen, rowBodyEnd);
				cPos = skipped !== -1 ? skipped : cOpen + 1;
				continue;
			}
			const cTagEnd = sdata.indexOf(">", cOpen + 1);
			if (cTagEnd === -1 || cTagEnd >= rowBodyEnd) {
				break;
			}
			if (cNext === 47 || cNext === 63) {
				cPos = cTagEnd + 1;
				continue;
			}
			let cNameEnd = cOpen + 1;
			while (cNameEnd < cTagEnd) {
				const ch = sdata.charCodeAt(cNameEnd);
				if (ch <= 32 || ch === 47) {
					break;
				}
				++cNameEnd;
			}
			const cPrefixLen = matchLocalTagName(sdata, cOpen + 1, cNameEnd, "c");
			if (cPrefixLen === -1) {
				cPos = cTagEnd + 1;
				continue;
			}

			budget.charge("worksheet cell", 1);
			const cSelfClosing = sdata.charCodeAt(cTagEnd - 1) === 47;
			const cBodyStart = cTagEnd + 1;
			let cBodyEnd: number;
			if (cSelfClosing) {
				cBodyEnd = cBodyStart;
				cPos = cBodyStart;
			} else {
				const cCloseStart = findClosingTagStart(sdata, cBodyStart, rowBodyEnd, "c", "</c>", cPrefixLen > 0);
				if (cCloseStart !== -1) {
					cBodyEnd = cCloseStart;
					cPos = lastCloseTagEnd;
				} else {
					cBodyEnd = rowBodyEnd;
					cPos = rowBodyEnd;
				}
			}

			// Inline <c> attribute scan to avoid per-cell closure allocation
			let ref: string | undefined;
			let cellType = "n";
			let cellStyle = 0;
			let cellCm: string | undefined;
			let hasCellType = false;
			let hasCellStyle = false;
			{
				let ai = cNameEnd;
				const aEnd = cSelfClosing ? cTagEnd - 1 : cTagEnd;
				let attrCount = 0;
				while (ai < aEnd) {
					while (ai < aEnd && sdata.charCodeAt(ai) <= 32) {
						++ai;
					}
					if (ai >= aEnd || sdata.charCodeAt(ai) === 47) {
						break;
					}
					const rawNameStart = ai;
					let colonPos = -1;
					while (ai < aEnd) {
						const c = sdata.charCodeAt(ai);
						if (c === 61 || c <= 32 || c === 47 || c === 62) {
							break;
						}
						if (c === 58 && colonPos === -1) {
							colonPos = ai;
						}
						++ai;
					}
					const rawNameEnd = ai;
					while (ai < aEnd && sdata.charCodeAt(ai) <= 32) {
						++ai;
					}
					if (ai >= aEnd || sdata.charCodeAt(ai) !== 61) {
						continue;
					}
					++ai;
					while (ai < aEnd && sdata.charCodeAt(ai) <= 32) {
						++ai;
					}
					if (ai >= aEnd) {
						break;
					}
					const q = sdata.charCodeAt(ai);
					let vs: number;
					let ve: number;
					if (q === 34 || q === 39) {
						vs = ai + 1;
						const closeQ = sdata.indexOf(q === 34 ? '"' : "'", vs);
						if (closeQ === -1 || closeQ > aEnd) {
							break;
						}
						ve = closeQ;
						ai = closeQ + 1;
					} else {
						vs = ai;
						while (ai < aEnd) {
							const c = sdata.charCodeAt(ai);
							if (c <= 32 || c === 47 || c === 62) {
								break;
							}
							++ai;
						}
						ve = ai;
					}
					if (++attrCount > maxXmlAttributesPerTag) {
						throw new XlsxError(
							"LIMIT_EXCEEDED",
							`Invalid XML: XML attribute count ${attrCount} exceeds limit ${maxXmlAttributesPerTag}`,
						);
					}
					let ns = rawNameStart;
					let ne = rawNameEnd;
					let isExt = false;
					if (colonPos === -1) {
						for (let k = rawNameStart + 1; k < rawNameEnd; ++k) {
							if (sdata.charCodeAt(k) === 95) {
								ne = k;
								break;
							}
						}
					} else {
						ns = colonPos + 1;
						isExt =
							colonPos - rawNameStart >= 3 &&
							sdata.charCodeAt(colonPos - 3) === 101 &&
							sdata.charCodeAt(colonPos - 2) === 120 &&
							sdata.charCodeAt(colonPos - 1) === 116;
					}
					const nLen = ne - ns;
					if (nLen === 1) {
						const ch = sdata.charCodeAt(ns) | 32;
						if (ch === 114) {
							if (!isExt || ref === undefined) {
								ref = sdata.slice(vs, ve);
							}
						} else if (ch === 116) {
							if (!isExt || !hasCellType) {
								cellType = sdata.slice(vs, ve);
								hasCellType = true;
							}
						} else if (ch === 115) {
							if (!isExt || !hasCellStyle) {
								cellStyle = parseInt(sdata.slice(vs, ve), 10) || 0;
								hasCellStyle = true;
							}
						}
					} else if (nLen === 2 && eqAttrLower(sdata, ns, ne, "cm")) {
						if (!isExt || cellCm === undefined) {
							cellCm = sdata.slice(vs, ve);
						}
					}
				}
			}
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

			// Scan child elements (<v>, <f>, <is>) linearly inside [cBodyStart, cBodyEnd)
			let v: string | null = null;
			let hasFormulaTag = false;
			let fAttrStart = 0;
			let fAttrEnd = 0;
			let fContent: string | null = null;
			let isContent: string | null = null;

			if (cBodyStart < cBodyEnd) {
				// Fast path for the common `<v>...</v>` body without sibling tags
				if (
					sdata.charCodeAt(cBodyStart) === 60 &&
					sdata.charCodeAt(cBodyStart + 1) === 118 &&
					sdata.charCodeAt(cBodyStart + 2) === 62 &&
					sdata.endsWith("</v>", cBodyEnd) &&
					sdata.indexOf("<", cBodyStart + 3) === cBodyEnd - 4
				) {
					v = sdata.slice(cBodyStart + 3, cBodyEnd - 4);
				} else {
					let innerPos = cBodyStart;
					while (innerPos < cBodyEnd) {
						const tOpen = sdata.indexOf("<", innerPos);
						if (tOpen === -1 || tOpen >= cBodyEnd) {
							break;
						}
						const tNext = sdata.charCodeAt(tOpen + 1);
						if (tNext === 33) {
							const skipped = skipXmlSpecial(sdata, tOpen, cBodyEnd);
							innerPos = skipped !== -1 ? skipped : tOpen + 1;
							continue;
						}
						const tEnd = sdata.indexOf(">", tOpen + 1);
						if (tEnd === -1 || tEnd >= cBodyEnd) {
							break;
						}
						if (tNext === 47 || tNext === 63) {
							innerPos = tEnd + 1;
							continue;
						}
						let tNameEnd = tOpen + 1;
						while (tNameEnd < tEnd) {
							const ch = sdata.charCodeAt(tNameEnd);
							if (ch <= 32 || ch === 47) {
								break;
							}
							++tNameEnd;
						}
						const tSelfClosing = sdata.charCodeAt(tEnd - 1) === 47;

						const vPrefixLen = matchLocalTagName(sdata, tOpen + 1, tNameEnd, "v");
						if (vPrefixLen !== -1) {
							if (tSelfClosing) {
								innerPos = tEnd + 1;
							} else {
								const vCloseStart = findClosingTagStart(
									sdata,
									tEnd + 1,
									cBodyEnd,
									"v",
									"</v>",
									vPrefixLen > 0,
								);
								if (vCloseStart !== -1) {
									if (v === null) {
										v = sdata.slice(tEnd + 1, vCloseStart);
									}
									innerPos = lastCloseTagEnd;
								} else {
									innerPos = tEnd + 1;
								}
							}
							continue;
						}

						const fPrefixLen = matchLocalTagName(sdata, tOpen + 1, tNameEnd, "f");
						if (fPrefixLen !== -1) {
							if (!hasFormulaTag) {
								hasFormulaTag = true;
								fAttrStart = tNameEnd;
								fAttrEnd = tSelfClosing ? tEnd - 1 : tEnd;
							}
							if (tSelfClosing) {
								innerPos = tEnd + 1;
							} else {
								const fCloseStart = findClosingTagStart(
									sdata,
									tEnd + 1,
									cBodyEnd,
									"f",
									"</f>",
									fPrefixLen > 0,
								);
								if (fCloseStart !== -1) {
									if (fContent === null) {
										fContent = sdata.slice(tEnd + 1, fCloseStart);
									}
									innerPos = lastCloseTagEnd;
								} else {
									innerPos = tEnd + 1;
								}
							}
							continue;
						}

						const isPrefixLen = matchLocalTagName(sdata, tOpen + 1, tNameEnd, "is");
						if (isPrefixLen !== -1) {
							if (tSelfClosing) {
								innerPos = tEnd + 1;
							} else {
								const isCloseStart = findClosingTagStart(
									sdata,
									tEnd + 1,
									cBodyEnd,
									"is",
									"</is>",
									isPrefixLen > 0,
								);
								if (isCloseStart !== -1) {
									if (isContent === null) {
										isContent = sdata.slice(tEnd + 1, isCloseStart);
									}
									innerPos = lastCloseTagEnd;
								} else {
									innerPos = tEnd + 1;
								}
							}
							continue;
						}

						innerPos = tEnd + 1;
					}
				}
			}

			const preserveFormula = hasFormulaTag && cellFormula;
			let cell: CellObject;

			switch (cellType) {
				case "s": // shared string - value is an index into the SST
					if (v !== null) {
						const idx = parseInt(v, 10);
						if (strs !== undefined) {
							const entry = strs[idx];
							if (entry) {
								opts.textBudget.charge(
									"referenced worksheet string character",
									(entry.t?.length ?? 0) +
										(entry.r?.length ?? 0) +
										(cellHTML ? (entry.h?.length ?? 0) : 0),
								);
								cell = { t: "s", v: entry.t };
								if (cellHTML && entry.h) {
									cell.h = entry.h;
								}
								if (entry.r) {
									cell.r = entry.r;
								}
							} else {
								cell = { t: "s", v: "" };
							}
						} else {
							cell = { t: "s", v: "" };
							// Store SST index for later resolution via resolveSharedStrings()
							(cell as any)._sstIdx = idx;
						}
					} else {
						cell = { t: "z" };
					}
					break;
				case "str": // formula result that is a string
					cell = { t: "s", v: v ? unescapeXml(v) : "" };
					break;
				case "inlineStr": {
					if (isContent !== null) {
						const inlineString = parseStringItem(isContent, opts);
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
						if (!preserveFormula && !sheetStubs) {
							continue;
						}
						cell = preserveFormula ? { t: "n" } : { t: "z" };
					}
					break;
			}

			// Apply style reference from the cached cellXf table
			const cachedStyle = styles ? getCachedStyle(cellStyle) : null;
			if (cachedStyle) {
				if (cellStyle > 0 || cachedStyle.numFmtId !== 0) {
					cell.XF = { numFmtId: cachedStyle.numFmtId, numFmt: cachedStyle.numberFormat };
				}
				if (cellStyles && cachedStyle.styleTemplate) {
					cell.s = { ...cachedStyle.styleTemplate };
				}
				if (cellNF && cachedStyle.numberFormat) {
					cell.z = cachedStyle.numberFormat;
				}
			}

			// Extract formula
			if (preserveFormula) {
				let fType: string | undefined;
				let fSi: string | undefined;
				let fRef: string | undefined;
				let fDt: string | undefined;
				if (fAttrStart < fAttrEnd) {
					scanTagAttributes(sdata, fAttrStart, fAttrEnd, maxXmlAttributesPerTag, (ns, ne, vs, ve, isExt) => {
						const nLen = ne - ns;
						if (nLen === 1 && (sdata.charCodeAt(ns) | 32) === 116) {
							if (!isExt || fType === undefined) {
								fType = sdata.slice(vs, ve);
							}
						} else if (nLen === 2) {
							if (eqAttrLower(sdata, ns, ne, "si")) {
								if (!isExt || fSi === undefined) {
									fSi = sdata.slice(vs, ve);
								}
							} else if (eqAttrLower(sdata, ns, ne, "dt")) {
								if (!isExt || fDt === undefined) {
									fDt = sdata.slice(vs, ve);
								}
							}
						} else if (nLen === 3 && eqAttrLower(sdata, ns, ne, "ref")) {
							if (!isExt || fRef === undefined) {
								fRef = sdata.slice(vs, ve);
							}
						}
					});
				}
				const formula = fContent !== null ? unescapeXml(fContent) : undefined;
				if (formula && formula.length > 8192) {
					throw new XlsxError("LIMIT_EXCEEDED", "Worksheet formula exceeds the 8,192-character limit");
				}
				if (fType === "shared" && fSi != null) {
					if (formula) {
						cell.f = formula;
						sharedFormulas.set(fSi, { formula, origin: ref, originAddr: { r: R, c: C } });
						unresolvedSharedFormulaIds.delete(fSi);
					} else {
						const master = sharedFormulas.get(fSi);
						if (master) {
							cell.f = expandFormula(master, R, C);
						} else {
							pendingSharedFormulas.push({ cell, ref, targetR: R, targetC: C, si: fSi });
							unresolvedSharedFormulaIds.add(fSi);
						}
					}
				} else if (formula !== undefined) {
					cell.f = formula;
				}
				if (fType === "array" && fRef) {
					cell.F = unescapeXml(fRef); // Array formula range
					const cellMetadata = cellCm ? opts.xlmeta?.Cell?.[Number(cellCm) - 1] : undefined;
					cell.D = fDt === "1" || cellMetadata?.type === "XLDAPR";
				}
			}

			// Format the cell value as display text
			if (cell.t === "n") {
				const nfmt = cachedStyle ? cachedStyle.numberFormat : workbookNumberFormat(0, styles?.NumberFmt);
				if (cellText && typeof cell.v === "number" && nfmt) {
					try {
						cell.w = formatNumber(nfmt, cell.v, formatOpts);
					} catch {}
				}
				opts.textBudget.charge("formatted worksheet character", cell.w?.length ?? 0);
				// Date typing is independent from display-text generation.
				if (cellDates && cell.XF && cachedStyle) {
					const fmtKind = cachedStyle.fmtKind;
					if (fmtKind !== "none" && fmtKind !== "time" && typeof cell.v === "number") {
						cell.t = "d";
						cell.v = serialNumberToDate(cell.v, date1904);
					}
				}
			}

			// Store cell in dense or sparse mode
			if (dense) {
				if (!denseRow) {
					denseRow = [];
					denseData![R] = denseRow;
				}
				denseRow[C] = cell;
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
		pending.cell.f = expandFormula(master, pending.targetR, pending.targetC);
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
	strs?: SST,
	skipPartLimitCheck?: boolean,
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
	if (!skipPartLimitCheck) {
		assertXmlPartLimits("worksheet.xml", data, opts);
	}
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

	// Split the XML at the <sheetData> section using indexOf fast-path before regex fallback
	let data1 = "";
	let data2 = "";
	let sheetDataBody: string | null = null;
	if (data.indexOf("<!--") === -1) {
		const fastSdOpen = data.indexOf("<sheetData");
		if (fastSdOpen !== -1) {
			const afterTagName = data.charCodeAt(fastSdOpen + 10);
			if (afterTagName === 62 || afterTagName <= 32 || afterTagName === 47) {
				const fastSdTagEnd = data.indexOf(">", fastSdOpen + 10);
				if (fastSdTagEnd !== -1 && data.charCodeAt(fastSdTagEnd - 1) !== 47) {
					const fastSdClose = data.indexOf("</sheetData>", fastSdTagEnd + 1);
					if (fastSdClose !== -1) {
						data1 = data.slice(0, fastSdOpen);
						sheetDataBody = data.slice(fastSdTagEnd + 1, fastSdClose);
						data2 = data.slice(fastSdClose + 12);
					}
				}
			}
		}
	}
	if (sheetDataBody === null) {
		const sdMatch = firstElement(data, "sheetData");
		if (sdMatch) {
			data1 = data.slice(0, sdMatch.start); // Content before sheetData
			sheetDataBody = data.slice(sdMatch.contentStart, sdMatch.contentEnd);
			data2 = data.slice(sdMatch.end); // Content after sheetData
		} else {
			data1 = data2 = data;
		}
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
	if (sheetDataBody !== null) {
		parseSheetData(sheetDataBody, s, opts, refguess, _themes, styles, wb, budget, maxWorksheetRows, strs);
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
export function writeWorksheetXml(
	ws: WorkSheet,
	opts: any,
	_idx: number,
	rels: Relationships,
	_wb: any,
	sparseRowBuckets?: Map<number, { col: number; cell: CellObject }[]>,
): string {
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

	const cellStyleIds = opts.styleRegistry?.cellStyleIds as WeakMap<CellObject, number> | undefined;
	const rows = new Map<number, { col: number; cell: CellObject }[]>();
	let maxRow = -1;
	let maxCol = -1;
	const declared = ws["!ref"] ? safeDecodeRange(ws["!ref"]) : undefined;
	if (declared) {
		rangeCellCount(declared, "worksheet export range");
	}
	let minRow = declared?.s.r ?? XLSX_MAX_ROWS;
	let minCol = declared?.s.c ?? XLSX_MAX_COLUMNS;
	const collectCell = (r: number, c: number, cell: CellObject): void => {
		budget.charge("worksheet export cell", 1);
		const hasHyperlink = typeof cell.l?.Target === "string" && cell.l.Target.length > 0;
		const inRange = declared && r >= declared.s.r && r <= declared.e.r && c >= declared.s.c && c <= declared.e.c;
		if (
			!hasHyperlink &&
			(!inRange || (cell.t === "z" && (cellStyleIds ? cellStyleIds.get(cell) : undefined) == null))
		) {
			return;
		}
		let cells = rows.get(r);
		if (!cells) {
			cells = [];
			rows.set(r, cells);
		}
		cells.push({ col: c, cell });
		if (r < minRow) {
			minRow = r;
		}
		if (c < minCol) {
			minCol = c;
		}
		if (r > maxRow) {
			maxRow = r;
		}
		if (c > maxCol) {
			maxCol = c;
		}
	};

	const denseData = ws["!data"];
	if (denseData != null) {
		const scanDenseRow = (r: number, row: (CellObject | undefined)[]): void => {
			if (row.length <= 1024) {
				for (let c = 0; c < row.length; ++c) {
					const cell = row[c];
					if (cell) {
						collectCell(r, c, cell);
					}
				}
			} else {
				for (const columnKey of Object.keys(row)) {
					const c = Number(columnKey);
					if (!Number.isInteger(c) || String(c) !== columnKey || c < 0 || c >= XLSX_MAX_COLUMNS) {
						continue;
					}
					const cell = row[c];
					if (cell) {
						collectCell(r, c, cell);
					}
				}
			}
		};
		if (denseData.length <= 65_536) {
			for (let r = 0; r < denseData.length; ++r) {
				const row = denseData[r];
				if (row) {
					scanDenseRow(r, row);
				}
			}
		} else {
			for (const rowKey of Object.keys(denseData)) {
				const r = Number(rowKey);
				if (!Number.isInteger(r) || String(r) !== rowKey || r < 0 || r >= XLSX_MAX_ROWS) {
					continue;
				}
				const row = denseData[r];
				if (row) {
					scanDenseRow(r, row);
				}
			}
		}
	} else if (sparseRowBuckets !== undefined) {
		for (const [r, bucket] of sparseRowBuckets) {
			for (let i = 0; i < bucket.length; ++i) {
				const entry = bucket[i];
				collectCell(r, entry.col, entry.cell);
			}
		}
	} else {
		for (const { r, c, cell } of worksheetCells(ws)) {
			collectCell(r, c, cell);
		}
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
	const colNames: string[] = [];
	const getColName = (col: number): string => {
		let name = colNames[col];
		if (name === undefined) {
			name = encodeCol(col);
			colNames[col] = name;
		}
		return name;
	};
	const bookSST = !!opts.bookSST;
	const cellDates = !!opts.cellDates;
	const date1904 = _wb?.Workbook?.WBProps?.date1904;

	const rowIndexes =
		rowMetadataIndexes.length === 0 ? [...rows.keys()] : [...new Set([...rows.keys(), ...rowMetadataIndexes])];
	rowIndexes.sort((a, b) => a - b);
	for (let ri = 0; ri < rowIndexes.length; ++ri) {
		const rowIdx = rowIndexes[ri];
		const row_cells: string[] = [];
		const cells = rows.get(rowIdx);
		if (cells && cells.length > 1) {
			let sorted = true;
			for (let k = 1; k < cells.length; ++k) {
				if (cells[k].col < cells[k - 1].col) {
					sorted = false;
					break;
				}
			}
			if (!sorted) {
				cells.sort((a, b) => a.col - b.col);
			}
		}
		const rowNum = String(rowIdx + 1);
		const cellCount = cells ? cells.length : 0;
		for (let ci = 0; ci < cellCount; ++ci) {
			const entry = cells![ci];
			const colIdx = entry.col;
			const cell = entry.cell;
			const styleIndex = cellStyleIds ? cellStyleIds.get(cell) : undefined;
			const addr = getColName(colIdx) + rowNum;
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
				if (!bookSST || cell.f) {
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
					if (cellDates) {
						cellValueStr = cell.v.toISOString();
						cellTypeAttr = "d";
					} else {
						// Convert date to serial number for non-cellDates mode
						cellValueStr = String(dateToSerialNumber(cell.v, date1904));
					}
					break;
				case "s": {
					if (!cell.f && bookSST) {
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
