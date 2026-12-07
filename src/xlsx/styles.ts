import { decodeWorksheetCell } from "../utils/cell.js";
import {
	DEFAULT_MAX_EXPORT_CELLS,
	DEFAULT_MAX_WORKBOOK_CELLS,
	WorksheetCellBudget,
	XLSX_MAX_COLUMNS,
	XLSX_MAX_ROWS,
} from "../utils/worksheet-budget.js";
import { elementText, firstElement, scanElements, scanTags } from "../xml/scan.js";
import type {
	WorkBook,
	WorkSheet,
	CellObject,
	CellStyle,
	StyleColor,
	CellFont,
	CellFill,
	CellBorder,
	CellBorderSide,
	CellAlignment,
} from "../types.js";
import { XlsxError } from "../errors.js";
import { parseXmlTag, XML_HEADER } from "../xml/parser.js";
import { escapeXml, unescapeXml } from "../xml/escape.js";
import { writeXmlElement } from "../xml/writer.js";
import { XMLNS_main } from "../xml/namespaces.js";
import { assertNumberFormatLength, builtinFormatTable, workbookNumberFormat } from "../ssf/table.js";

/** Parsed style information from styles.xml */
export interface StylesData {
	NumberFmt: Record<number, string>;
	CellXf: CellXfEntry[];
	Fonts: CellFont[];
	Fills: CellFill[];
	Borders: CellBorder[];
}

/** A single cell format (xf) entry from the cellXfs collection */
export interface CellXfEntry {
	numFmtId: number;
	fontId?: number;
	fillId?: number;
	borderId?: number;
	xfId?: number;
	applyNumberFormat?: boolean;
	applyFont?: boolean;
	applyFill?: boolean;
	applyBorder?: boolean;
	applyAlignment?: boolean;
	alignment?: CellAlignment;
}

interface StyleXf {
	numFmtId: number;
	fontId: number;
	fillId: number;
	borderId: number;
	alignment?: CellAlignment;
	applyNumberFormat?: boolean;
	applyFont?: boolean;
	applyFill?: boolean;
	applyBorder?: boolean;
	applyAlignment?: boolean;
}

export interface StyleRegistry {
	cellStyleIds: WeakMap<CellObject, number>;
	numFmts: Map<number, string>;
	fonts: CellFont[];
	fills: CellFill[];
	borders: CellBorder[];
	cellXfs: StyleXf[];
	hasStyles: boolean;
}

const DEFAULT_FONT: CellFont = { name: "Calibri", size: 11 };
const DEFAULT_FILL: CellFill = {};
const GRAY125_FILL: CellFill = { patternType: "solid" };
const DEFAULT_BORDER: CellBorder = {};

function fontKey(font: CellFont): string {
	return (
		(font.name ?? "") + "\0" + (font.size ?? "") + "\0" + (font.bold ? "1" : "0") + "\0" + (font.color?.rgb ?? "")
	);
}

function fillKey(fill: CellFill): string {
	return (fill.patternType ?? "") + "\0" + (fill.fgColor?.rgb ?? "");
}

function borderSideKey(side?: CellBorderSide): string {
	if (!side) {
		return "";
	}
	return side.style + ":" + (side.color?.rgb ?? "");
}

function borderKey(border: CellBorder): string {
	return (
		borderSideKey(border.top) +
		"|" +
		borderSideKey(border.right) +
		"|" +
		borderSideKey(border.bottom) +
		"|" +
		borderSideKey(border.left)
	);
}

function xfKey(xf: StyleXf): string {
	const a = xf.alignment;
	const alignPart = a ? `${a.horizontal ?? ""}|${a.vertical ?? ""}|${a.wrapText ? 1 : 0}` : "";
	return `${xf.numFmtId}|${xf.fontId}|${xf.fillId}|${xf.borderId}|${xf.applyNumberFormat ? 1 : 0}${xf.applyFont ? 1 : 0}${xf.applyFill ? 1 : 0}${xf.applyBorder ? 1 : 0}${xf.applyAlignment ? 1 : 0}|${alignPart}`;
}

function normalizeColor(color?: StyleColor, opts?: any): StyleColor | undefined {
	const raw = color?.argb || color?.rgb;
	if (!raw) {
		return undefined;
	}
	const normalized = raw.charCodeAt(0) === 35 ? raw.slice(1).toUpperCase() : raw.toUpperCase();
	let rgb = "";
	if (normalized.length === 6 && /^[0-9A-F]{6}$/.test(normalized)) {
		rgb = "FF" + normalized;
	} else if (normalized.length === 8 && /^[0-9A-F]{8}$/.test(normalized)) {
		rgb = normalized;
	} else {
		if (opts?.WTF) {
			throw new XlsxError("UNSUPPORTED", "Unsupported style color: " + raw);
		}
		return undefined;
	}
	return { rgb };
}

function normalizeFont(font?: CellFont, opts?: any): CellFont | undefined {
	if (!font) {
		return undefined;
	}
	const out: CellFont = {};
	let hasAny = false;
	if (font.name) {
		out.name = font.name;
		hasAny = true;
	}
	if (typeof font.size === "number") {
		out.size = font.size;
		hasAny = true;
	}
	if (font.bold) {
		out.bold = true;
		hasAny = true;
	}
	const color = normalizeColor(font.color, opts);
	if (color) {
		out.color = color;
		hasAny = true;
	}
	return hasAny ? out : undefined;
}

function normalizeFill(fill?: CellFill, opts?: any): CellFill | undefined {
	if (!fill) {
		return undefined;
	}
	if (fill.patternType && fill.patternType !== "solid") {
		if (opts?.WTF) {
			throw new XlsxError("UNSUPPORTED", "Unsupported fill pattern: " + fill.patternType);
		}
		return undefined;
	}
	const color = normalizeColor(fill.fgColor, opts);
	if (!color) {
		return undefined;
	}
	return { patternType: "solid", fgColor: color };
}

function normalizeBorder(border?: CellBorder, opts?: any): CellBorder | undefined {
	if (!border) {
		return undefined;
	}
	const out: CellBorder = {};
	let hasAny = false;
	for (const side of ["top", "right", "bottom", "left"] as const) {
		const input = border[side];
		if (!input) {
			continue;
		}
		if (input.style !== "thin" && input.style !== "medium") {
			if (opts?.WTF) {
				throw new XlsxError("UNSUPPORTED", "Unsupported border style: " + input.style);
			}
			continue;
		}
		const color = normalizeColor(input.color, opts);
		out[side] = color ? { style: input.style, color } : { style: input.style };
		hasAny = true;
	}
	return hasAny ? out : undefined;
}

function normalizeAlignment(alignment?: CellAlignment, opts?: any): CellAlignment | undefined {
	if (!alignment) {
		return undefined;
	}
	const out: CellAlignment = {};
	let hasAny = false;
	if (alignment.horizontal === "left" || alignment.horizontal === "center" || alignment.horizontal === "right") {
		out.horizontal = alignment.horizontal;
		hasAny = true;
	} else if (alignment.horizontal && opts?.WTF) {
		throw new XlsxError("UNSUPPORTED", "Unsupported horizontal alignment: " + alignment.horizontal);
	}
	if (alignment.vertical === "top" || alignment.vertical === "middle" || alignment.vertical === "bottom") {
		out.vertical = alignment.vertical;
		hasAny = true;
	} else if (alignment.vertical && opts?.WTF) {
		throw new XlsxError("UNSUPPORTED", "Unsupported vertical alignment: " + alignment.vertical);
	}
	if (alignment.wrapText) {
		out.wrapText = true;
		hasAny = true;
	}
	return hasAny ? out : undefined;
}

function getOrAddWithKey<T>(items: T[], seen: Map<string, number>, key: string, value: T): number {
	const existing = seen.get(key);
	if (existing != null) {
		return existing;
	}
	const id = items.length;
	items.push(value);
	seen.set(key, id);
	return id;
}

const builtinNumFmtIds = new Map<string, number>();
for (const [id, format] of Object.entries(builtinFormatTable)) {
	if (!builtinNumFmtIds.has(format)) {
		builtinNumFmtIds.set(format, Number(id));
	}
}

function eachWorksheetCell(ws: WorkSheet, callback: (cell: CellObject) => void): void {
	const data = ws["!data"];
	if (data) {
		const scanRow = (row: (CellObject | undefined)[]): void => {
			if (row.length <= 1024) {
				for (let c = 0; c < row.length; ++c) {
					const cell = row[c];
					if (cell) {
						callback(cell);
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
						callback(cell);
					}
				}
			}
		};
		if (data.length <= 65_536) {
			for (let r = 0; r < data.length; ++r) {
				const row = data[r];
				if (row) {
					scanRow(row);
				}
			}
		} else {
			for (const rowKey of Object.keys(data)) {
				const r = Number(rowKey);
				if (!Number.isInteger(r) || String(r) !== rowKey || r < 0 || r >= XLSX_MAX_ROWS) {
					continue;
				}
				const row = data[r];
				if (row) {
					scanRow(row);
				}
			}
		}
		return;
	}
	for (const key of Object.keys(ws)) {
		if (key.charCodeAt(0) === 33) {
			continue;
		}
		if (!decodeWorksheetCell(key)) {
			continue;
		}
		const cell = ws[key] as CellObject | undefined;
		if (cell) {
			callback(cell);
		}
	}
}

interface CachedStyleParts {
	hasParts: boolean;
	fontId: number;
	fillId: number;
	borderId: number;
	alignment?: CellAlignment;
	numFmt?: string | number;
	directStyleId?: number;
}

export function buildStyleRegistry(wb: WorkBook, opts?: any): StyleRegistry {
	const registry: StyleRegistry = {
		cellStyleIds: new WeakMap(),
		numFmts: new Map(),
		fonts: [DEFAULT_FONT],
		fills: [DEFAULT_FILL, GRAY125_FILL],
		borders: [DEFAULT_BORDER],
		cellXfs: [{ numFmtId: 0, fontId: 0, fillId: 0, borderId: 0 }],
		hasStyles: false,
	};
	const fontIds = new Map<string, number>([[fontKey(DEFAULT_FONT), 0]]);
	const fillIds = new Map<string, number>([
		[fillKey(DEFAULT_FILL), 0],
		[fillKey(GRAY125_FILL), 1],
	]);
	const borderIds = new Map<string, number>([[borderKey(DEFAULT_BORDER), 0]]);
	const xfIds = new Map<string, number>([[xfKey(registry.cellXfs[0]), 0]]);
	const customNumFmts = new Map<string, number>();
	const styleObjCache = new Map<CellStyle, CachedStyleParts>();
	const numFmtOnlyStyleIds = new Map<string | number, number>();

	let nextNumFmtId = 164;
	const workbookBudget = new WorksheetCellBudget(
		opts?.maxWorkbookCells,
		DEFAULT_MAX_WORKBOOK_CELLS,
		"maxWorkbookCells",
	);
	const getNumFmtId = (format: string | number | undefined): number => {
		if (format == null) {
			return 0;
		}
		if (typeof format === "number") {
			return format;
		}
		assertNumberFormatLength(format);
		const known = builtinNumFmtIds.get(format) ?? customNumFmts.get(format);
		if (known !== undefined) {
			return known;
		}
		while (builtinFormatTable[nextNumFmtId]) {
			++nextNumFmtId;
		}
		const id = nextNumFmtId++;
		customNumFmts.set(format, id);
		registry.numFmts.set(id, format);
		return id;
	};

	const resolveXf = (
		fontId: number,
		fillId: number,
		borderId: number,
		alignment: CellAlignment | undefined,
		numFmt: string | number | undefined,
	): number => {
		const numFmtId = getNumFmtId(numFmt);
		const xf: StyleXf = { numFmtId, fontId, fillId, borderId };
		if (numFmtId !== 0) {
			xf.applyNumberFormat = true;
		}
		if (fontId !== 0) {
			xf.applyFont = true;
		}
		if (fillId !== 0) {
			xf.applyFill = true;
		}
		if (borderId !== 0) {
			xf.applyBorder = true;
		}
		if (alignment) {
			xf.alignment = alignment;
			xf.applyAlignment = true;
		}
		return getOrAddWithKey(registry.cellXfs, xfIds, xfKey(xf), xf);
	};

	for (const sheetName of wb.SheetNames) {
		const ws = wb.Sheets[sheetName];
		if (!ws) {
			continue;
		}
		const sheetBudget = new WorksheetCellBudget(
			opts?.maxWorksheetCells,
			DEFAULT_MAX_EXPORT_CELLS,
			"maxWorksheetCells",
			workbookBudget,
		);
		eachWorksheetCell(ws, (cell) => {
			sheetBudget.charge("worksheet style cell", 1);
			const style = cell.s;
			const cellNumFmt = cell.z ?? cell.XF?.numFmt;
			if (!style) {
				if (cellNumFmt == null) {
					return;
				}
				let styleId = numFmtOnlyStyleIds.get(cellNumFmt);
				if (styleId === undefined) {
					styleId = resolveXf(0, 0, 0, undefined, cellNumFmt);
					numFmtOnlyStyleIds.set(cellNumFmt, styleId);
				}
				registry.cellStyleIds.set(cell, styleId);
				if (styleId !== 0) {
					registry.hasStyles = true;
				}
				return;
			}

			let cached = styleObjCache.get(style);
			if (!cached) {
				const font = normalizeFont(style.font, opts);
				const fill = normalizeFill(style.fill, opts);
				const border = normalizeBorder(style.border, opts);
				const alignment = normalizeAlignment(style.alignment, opts);
				const numFmt = style.numFmt != null ? style.numFmt : undefined;
				const hasParts =
					font !== undefined ||
					fill !== undefined ||
					border !== undefined ||
					alignment !== undefined ||
					numFmt !== undefined;
				const fontId = font ? getOrAddWithKey(registry.fonts, fontIds, fontKey(font), font) : 0;
				const fillId = fill ? getOrAddWithKey(registry.fills, fillIds, fillKey(fill), fill) : 0;
				const borderId = border ? getOrAddWithKey(registry.borders, borderIds, borderKey(border), border) : 0;
				cached = {
					hasParts,
					fontId,
					fillId,
					borderId,
					alignment,
					numFmt,
					directStyleId: hasParts ? resolveXf(fontId, fillId, borderId, alignment, numFmt) : undefined,
				};
				styleObjCache.set(style, cached);
			}

			const effectiveNumFmt = cached.numFmt != null ? cached.numFmt : cellNumFmt;
			if (!cached.hasParts && effectiveNumFmt == null) {
				return;
			}

			const styleId =
				effectiveNumFmt === cached.numFmt && cached.directStyleId !== undefined
					? cached.directStyleId
					: resolveXf(cached.fontId, cached.fillId, cached.borderId, cached.alignment, effectiveNumFmt);
			registry.cellStyleIds.set(cell, styleId);
			if (styleId !== 0) {
				registry.hasStyles = true;
			}
		});
	}
	return registry;
}

export function getCellStyleIndex(opts: any, cell: CellObject): number | undefined {
	return opts?.styleRegistry?.cellStyleIds?.get(cell);
}

/**
 * Parse workbook-local number format definitions.
 */
function parseNumberFormats(data: string, styles: StylesData, opts: any): void {
	for (const tag of scanTags(data)) {
		if (tag.name !== "numFmt" || tag.closing) {
			continue;
		}
		const attrs = parseXmlTag(data.slice(tag.start, tag.end), undefined, undefined, opts);
		if (attrs.formatCode == null || !/^\d{1,10}$/.test(attrs.numFmtId ?? "")) {
			continue;
		}
		const format = unescapeXml(attrs.formatCode);
		assertNumberFormatLength(format);
		styles.NumberFmt[Number(attrs.numFmtId)] = format;
	}
}

function parseColor(tag: Record<string, any>): StyleColor | undefined {
	if (tag.rgb) {
		return { rgb: String(tag.rgb).toUpperCase() };
	}
	return undefined;
}

function parseFonts(t: string, styles: StylesData): void {
	for (const { start, end } of scanElements(t, "font")) {
		const fontXml = t.slice(start, end);
		const font: CellFont = {};
		const name = fontXml.match(/<(?:\w+:)?name\b[^<>]*\/>/);
		if (name) {
			const tag = parseXmlTag(name[0]);
			if (tag.val) {
				font.name = tag.val;
			}
		}
		const size = fontXml.match(/<(?:\w+:)?sz\b[^<>]*\/>/);
		if (size) {
			const tag = parseXmlTag(size[0]);
			if (tag.val) {
				font.size = parseFloat(tag.val);
			}
		}
		if (/<(?:\w+:)?b\b[^<>]*\/>/.test(fontXml)) {
			font.bold = true;
		}
		const color = fontXml.match(/<(?:\w+:)?color\b[^<>]*\/>/);
		if (color) {
			const parsed = parseColor(parseXmlTag(color[0]));
			if (parsed) {
				font.color = parsed;
			}
		}
		styles.Fonts.push(font);
	}
}

function parseFills(t: string, styles: StylesData): void {
	for (const { start, end } of scanElements(t, "fill")) {
		const fillXml = t.slice(start, end);
		const pattern = fillXml.match(/<(?:\w+:)?patternFill\b[^<>]*>/);
		const fill: CellFill = {};
		if (pattern) {
			const patternTag = parseXmlTag(pattern[0]);
			if (patternTag.patternType === "solid") {
				fill.patternType = "solid";
				const fg = fillXml.match(/<(?:\w+:)?fgColor\b[^<>]*\/>/);
				if (fg) {
					const parsed = parseColor(parseXmlTag(fg[0]));
					if (parsed) {
						fill.fgColor = parsed;
					}
				}
			}
		}
		styles.Fills.push(fill);
	}
}

function parseBorderSide(borderXml: string, side: "top" | "right" | "bottom" | "left"): CellBorderSide | undefined {
	const match = firstElement(borderXml, side);
	if (!match) {
		return undefined;
	}
	const tag = parseXmlTag(borderXml.slice(match.start, match.contentStart));
	if (tag.style !== "thin" && tag.style !== "medium") {
		return undefined;
	}
	const color = borderXml.slice(match.contentStart, match.contentEnd).match(/<(?:\w+:)?color\b[^<>]*\/>/);
	const parsedColor = color ? parseColor(parseXmlTag(color[0])) : undefined;
	return parsedColor ? { style: tag.style, color: parsedColor } : { style: tag.style };
}

function parseBorders(t: string, styles: StylesData): void {
	for (const { start, end } of scanElements(t, "border")) {
		const borderXml = t.slice(start, end);
		const border: CellBorder = {};
		for (const side of ["top", "right", "bottom", "left"] as const) {
			const parsed = parseBorderSide(borderXml, side);
			if (parsed) {
				border[side] = parsed;
			}
		}
		styles.Borders.push(border);
	}
}

/**
 * Parse <cellXfs> section, extracting cell format entries that map style indices
 * to number format, font, fill, and border IDs.
 */
function parseCellFormats(t: string, styles: StylesData): void {
	let xf: CellXfEntry | null = null;
	for (const tag of scanTags(t)) {
		if (tag.closing) {
			if (tag.name === "xf") {
				xf = null;
			}
			continue;
		}
		if (tag.name !== "xf" && tag.name !== "alignment") {
			continue;
		}
		const parsedTag = parseXmlTag(t.slice(tag.start, tag.end));
		switch (tag.name) {
			case "xf":
				xf = {
					numFmtId: parseInt(parsedTag.numFmtId, 10) || 0,
					fontId: parseInt(parsedTag.fontId, 10) || 0,
					fillId: parseInt(parsedTag.fillId, 10) || 0,
					borderId: parseInt(parsedTag.borderId, 10) || 0,
					xfId: parseInt(parsedTag.xfId, 10) || 0,
				};
				if (parsedTag.applyNumberFormat) {
					xf.applyNumberFormat = parsedTag.applyNumberFormat === "1";
				}
				if (parsedTag.applyFont) {
					xf.applyFont = parsedTag.applyFont === "1";
				}
				if (parsedTag.applyFill) {
					xf.applyFill = parsedTag.applyFill === "1";
				}
				if (parsedTag.applyBorder) {
					xf.applyBorder = parsedTag.applyBorder === "1";
				}
				if (parsedTag.applyAlignment) {
					xf.applyAlignment = parsedTag.applyAlignment === "1";
				}
				styles.CellXf.push(xf);
				if (tag.selfClosing) {
					xf = null;
				}
				break;
			case "alignment":
				if (xf) {
					const alignment: CellAlignment = {};
					if (
						parsedTag.horizontal === "left" ||
						parsedTag.horizontal === "center" ||
						parsedTag.horizontal === "right"
					) {
						alignment.horizontal = parsedTag.horizontal;
					}
					if (
						parsedTag.vertical === "top" ||
						parsedTag.vertical === "center" ||
						parsedTag.vertical === "bottom"
					) {
						alignment.vertical = parsedTag.vertical === "center" ? "middle" : parsedTag.vertical;
					}
					if (parsedTag.wrapText === "1") {
						alignment.wrapText = true;
					}
					if (Object.keys(alignment).length > 0) {
						xf.alignment = alignment;
					}
				}
				break;
		}
	}
}

export function getStyleFromXf(styles: StylesData, styleIndex: number): CellStyle | undefined {
	const xf = styles.CellXf[styleIndex];
	if (!xf) {
		return undefined;
	}
	const style: CellStyle = {};
	const font = styles.Fonts[xf.fontId || 0];
	if (font && Object.keys(font).length > 0) {
		style.font = font;
	}
	const fill = styles.Fills[xf.fillId || 0];
	if (fill && fill.patternType === "solid" && fill.fgColor) {
		style.fill = fill;
	}
	const border = styles.Borders[xf.borderId || 0];
	if (border && Object.keys(border).length > 0) {
		style.border = border;
	}
	if (xf.alignment) {
		style.alignment = xf.alignment;
	}
	if (xf.numFmtId) {
		style.numFmt = workbookNumberFormat(xf.numFmtId, styles.NumberFmt);
	}
	return Object.keys(style).length > 0 ? style : undefined;
}

/**
 * Parse a styles.xml file into a StylesData structure.
 *
 * Extracts custom number formats and cell format (xf) entries. Fonts, fills,
 * and borders arrays are initialized but not fully parsed in this implementation.
 *
 * @param data - Raw XML string of the styles.xml file
 * @param _themes - Parsed theme data (reserved for theme-based color resolution)
 * @param opts - Parsing options
 * @returns Parsed style data containing number formats and cell format entries
 */
export function parseStylesXml(data: string, _themes?: any, opts?: any): StylesData {
	const styles: StylesData = {
		NumberFmt: {},
		CellXf: [],
		Fonts: [],
		Fills: [],
		Borders: [],
	};

	if (!data) {
		return styles;
	}

	/* numFmts - custom number format definitions */
	const numFmts = elementText(data, "numFmts");
	if (numFmts) {
		parseNumberFormats(numFmts, styles, opts);
	}

	const fonts = elementText(data, "fonts");
	if (fonts) {
		parseFonts(fonts, styles);
	}

	const fills = elementText(data, "fills");
	if (fills) {
		parseFills(fills, styles);
	}

	const borders = elementText(data, "borders");
	if (borders) {
		parseBorders(borders, styles);
	}

	/* cellXfs - cell format entries (style index -> format/font/fill/border IDs) */
	const cellXfs = elementText(data, "cellXfs");
	if (cellXfs) {
		parseCellFormats(cellXfs, styles);
	}

	return styles;
}

/**
 * Write a minimal styles.xml with default formatting.
 *
 * Produces a stylesheet with one "General" number format, one Calibri font,
 * two standard fills (none + gray125), one empty border, and two cell formats.
 * This is the minimum required for a valid XLSX file.
 *
 * @param _wb - WorkBook (reserved for future style extraction)
 * @param _opts - Write options
 * @returns Complete styles.xml string
 */
export function writeStylesXml(_wb: any, _opts: any): string {
	const lines: string[] = [XML_HEADER];
	const registry = _opts?.styleRegistry as StyleRegistry | undefined;
	lines.push(
		writeXmlElement("styleSheet", null, {
			xmlns: XMLNS_main[0],
			"xmlns:vt": "http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes",
		}),
	);

	const numFmts = registry?.numFmts || new Map<number, string>();
	if (numFmts.size > 0) {
		lines.push(
			'<numFmts count="' +
				numFmts.size +
				'">' +
				Array.from(numFmts.entries())
					.sort((a, b) => a[0] - b[0])
					.map(([id, code]) => '<numFmt numFmtId="' + id + '" formatCode="' + escapeXml(code) + '"/>')
					.join("") +
				"</numFmts>",
		);
	}

	const fonts = registry?.fonts || [DEFAULT_FONT];
	lines.push('<fonts count="' + fonts.length + '">' + fonts.map(writeFont).join("") + "</fonts>");

	const fills = registry?.fills || [DEFAULT_FILL, GRAY125_FILL];
	lines.push('<fills count="' + fills.length + '">' + fills.map(writeFill).join("") + "</fills>");

	const borders = registry?.borders || [DEFAULT_BORDER];
	lines.push('<borders count="' + borders.length + '">' + borders.map(writeBorder).join("") + "</borders>");

	// Cell Style Xfs - base format for the "Normal" style
	lines.push('<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>');

	const cellXfs = registry?.cellXfs || [
		{ numFmtId: 0, fontId: 0, fillId: 0, borderId: 0 },
		{ numFmtId: 0, fontId: 0, fillId: 0, borderId: 0 },
	];
	lines.push('<cellXfs count="' + cellXfs.length + '">' + cellXfs.map(writeCellXf).join("") + "</cellXfs>");

	// Cell Styles - the built-in "Normal" style
	lines.push('<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>');

	lines.push("</styleSheet>");
	// Convert self-closing <styleSheet .../> to opening tag <styleSheet ...>
	lines[1] = lines[1].replace("/>", ">");
	return lines.join("");
}

function writeFont(font: CellFont): string {
	const parts: string[] = [];
	parts.push('<sz val="' + (font.size || 11) + '"/>');
	if (font.color?.rgb) {
		parts.push('<color rgb="' + font.color.rgb + '"/>');
	} else {
		parts.push('<color theme="1"/>');
	}
	parts.push('<name val="' + escapeXml(font.name || "Calibri") + '"/>');
	parts.push('<family val="2"/>');
	if (font.bold) {
		parts.push("<b/>");
	}
	return "<font>" + parts.join("") + "</font>";
}

function writeFill(fill: CellFill): string {
	if (fill.patternType === "solid" && fill.fgColor?.rgb) {
		return (
			'<fill><patternFill patternType="solid"><fgColor rgb="' +
			fill.fgColor.rgb +
			'"/><bgColor indexed="64"/></patternFill></fill>'
		);
	}
	if (fill.patternType === "solid") {
		return '<fill><patternFill patternType="gray125"/></fill>';
	}
	return '<fill><patternFill patternType="none"/></fill>';
}

function writeBorder(border: CellBorder): string {
	const sides = ["left", "right", "top", "bottom"] as const;
	const out = sides.map((side) => writeBorderSide(side, border[side])).join("");
	return "<border>" + out + "<diagonal/></border>";
}

function writeBorderSide(side: string, border?: { style: "thin" | "medium"; color?: StyleColor }): string {
	if (!border) {
		return "<" + side + "/>";
	}
	const color = border.color?.rgb ? '<color rgb="' + border.color.rgb + '"/>' : "";
	return "<" + side + ' style="' + border.style + '">' + color + "</" + side + ">";
}

function writeCellXf(xf: StyleXf): string {
	const attrs: Record<string, string> = {
		numFmtId: String(xf.numFmtId),
		fontId: String(xf.fontId),
		fillId: String(xf.fillId),
		borderId: String(xf.borderId),
		xfId: "0",
	};
	if (xf.applyNumberFormat) {
		attrs.applyNumberFormat = "1";
	}
	if (xf.applyFont) {
		attrs.applyFont = "1";
	}
	if (xf.applyFill) {
		attrs.applyFill = "1";
	}
	if (xf.applyBorder) {
		attrs.applyBorder = "1";
	}
	if (xf.applyAlignment) {
		attrs.applyAlignment = "1";
	}
	if (!xf.alignment) {
		return writeXmlElement("xf", null, attrs);
	}
	const alignmentAttrs: Record<string, string> = {};
	if (xf.alignment.horizontal) {
		alignmentAttrs.horizontal = xf.alignment.horizontal;
	}
	if (xf.alignment.vertical) {
		alignmentAttrs.vertical = xf.alignment.vertical === "middle" ? "center" : xf.alignment.vertical;
	}
	if (xf.alignment.wrapText) {
		alignmentAttrs.wrapText = "1";
	}
	return writeXmlElement("xf", writeXmlElement("alignment", null, alignmentAttrs), attrs);
}
